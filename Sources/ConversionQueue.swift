import AppKit
import UniformTypeIdentifiers

/// Runs the conversions and reports progress to the UI.
///
/// Merge off: every dropped file is converted right away and saved next to the original.
/// Merge on: dropped files join an ordered list. Each is converted in the background as soon as it's added,
/// so by the time the user has arranged them, the Merge button only has to join the results.
@MainActor
final class ConversionQueue: ObservableObject {
    static let shared = ConversionQueue()

    enum Status: Equatable {
        case idle
        case working(name: String, index: Int, total: Int)
        case merging(done: Int, total: Int)
        /// What was made, and what went wrong with the rest (if anything).
        case finished([URL], problems: [String])
        case failed(String)
    }

    enum Settings {
        static let openWhenDone = "openWhenDone"
        static let replaceExisting = "replaceExisting"
    }

    @Published private(set) var status: Status = .idle
    @Published var isDropTargeted = false
    /// False while macOS prepares text recognition (see `AppDelegate`).
    // Every launch starts as "drop a file, get a PDF", whatever was chosen last time.
    @Published var output: OutputFormat = .pdf { didSet { if output != oldValue { prepareAll() } } }
    @Published var customPagesEnabled = false
    @Published var customPages = ""
    @Published var isMerging = false {
        didSet {
            guard isMerging != oldValue else { return }
            if !isMerging {
                clearMergeList()
                if output == .original { output = .pdf }
            }
        }
    }

    /// Set when the window was closed mid-batch: the app quits as soon as the work is finished.
    var quitWhenDone = false

    var isWorking: Bool { !jobs.isEmpty || mergeTask != nil }

    /// A finished or failed result can be cleared back to the empty drop zone.
    var canDismiss: Bool {
        switch status {
        case .finished, .failed: return !isWorking
        default: return false
        }
    }

    func dismiss() {
        guard canDismiss else { return }
        status = .idle
    }

    func prewarm() {
        Task { await ConversionEngine.shared.prewarm() }
    }

    /// Whether these files need text recognition, whose one-time setup can take a while.
    func needsRecognition(_ kinds: [FileKind]) -> Bool {
        (output == .pdf || output == .word || output == .original) && kinds.contains { $0 == .photo || $0 == .pdf }
    }

    // MARK: - Page selection

    /// nil means all pages. Throws if custom pages are on but the text can't be parsed.
    func currentSelection() throws -> PageSelection? {
        customPagesEnabled && output.allowsPageSelection ? try PageSelection(customPages) : nil
    }

    var selectionError: String? { customPagesEnabled ? Self.selectionError(customPages) : nil }

    static func selectionError(_ text: String) -> String? {
        guard !text.trimmingCharacters(in: .whitespaces).isEmpty else { return nil }
        do { _ = try PageSelection(text); return nil } catch { return error.localizedDescription }
    }

    // MARK: - Adding files

    func enqueue(_ urls: [URL], at position: Int? = nil) {
        // Finder hands over a multiple selection in no useful order; use the one its windows show.
        let files = urls.filter { FileKind($0) != nil }
            .sorted { $0.lastPathComponent.localizedStandardCompare($1.lastPathComponent) == .orderedAscending }
        guard !files.isEmpty else {
            report("Drop Word, PowerPoint, PDF or photo files")
            return
        }
        if isMerging { addToMergeList(files, at: position) } else { convertNow(files) }
    }

    // MARK: - Converting one by one

    private struct Job {
        let index: Int
        let source: URL
    }

    private var jobs: [Int: Job] = [:]                                        // still running or waiting
    private var results: [Int: (Job, Result<Converter.Output, Error>)] = [:]  // done, waiting for earlier files
    private var nextToSave = 0
    private var batchTotal = 0
    private var batchOutputs: [URL] = []
    private var batchErrors: [String] = []
    /// Never written over: everything this batch read or made.
    private var batchProtected: Set<String> = []

    private func convertNow(_ files: [URL]) {
        let selection: PageSelection?
        do {
            selection = try currentSelection()
        } catch {
            report("Custom pages: \(error.localizedDescription)")
            return
        }
        if jobs.isEmpty {
            batchTotal = 0; nextToSave = 0; batchOutputs = []; batchErrors = []; batchProtected = []
        }
        batchProtected.formUnion(files.map(Self.key))
        let format = output
        for source in files {
            let job = Job(index: batchTotal, source: source)
            jobs[job.index] = job
            batchTotal += 1
            Task {
                let result: Result<Converter.Output, Error>
                do { result = .success(try await Converter.convert(source, to: format, selection: selection)) } catch { result = .failure(error) }
                finish(job, result)
            }
        }
        startHelperIfWorthIt(for: jobs.values.map(\.source))
        showProgress()
    }

    /// Files are saved in the order they were dropped, whichever finishes first, so names never depend on luck.
    private func finish(_ job: Job, _ result: Result<Converter.Output, Error>) {
        results[job.index] = (job, result)
        while let (job, result) = results.removeValue(forKey: nextToSave) {
            nextToSave += 1
            do {
                let output = try result.get()
                defer { output.discard() }
                let saved = try Self.place(output, for: job.source, replaceExisting: replaceExisting, protected: batchProtected)
                batchOutputs.append(saved)
                batchProtected.insert(Self.key(saved))
            } catch {
                let reason = error.localizedDescription
                batchErrors.append(batchTotal > 1 ? "\(job.source.lastPathComponent): \(reason)" : reason)
            }
            jobs[job.index] = nil
        }
        if jobs.isEmpty { finishBatch() } else { showProgress() }
    }

    private func showProgress() {
        guard let current = jobs.values.min(by: { $0.index < $1.index }) else { return }
        status = .working(name: current.source.lastPathComponent, index: batchTotal - jobs.count + 1, total: batchTotal)
    }

    /// Shows a problem now, or adds it to the running batch's summary so it isn't lost.
    private func report(_ message: String) {
        if !jobs.isEmpty { batchErrors.append(message) } else if mergeTask == nil { status = .failed(message) }
    }

    private func finishBatch() {
        announce(batchOutputs, problems: batchErrors)
    }

    private func announce(_ outputs: [URL], problems: [String]) {
        status = outputs.isEmpty ? .failed(problems.joined(separator: "\n")) : .finished(outputs, problems: problems)
        if UserDefaults.standard.bool(forKey: Settings.openWhenDone) {
            outputs.forEach { NSWorkspace.shared.open($0) }
        }
        if !outputs.isEmpty { NSApp.requestUserAttention(.informationalRequest) }
        if quitWhenDone { NSApp.terminate(nil) }
    }

    private func startHelperIfWorthIt(for sources: [URL]) {
        guard sources.count(where: { FileKind($0)?.isOffice == true }) >= 3 else { return }
        Task { await EnginePool.shared.expectBatch() }
    }

    // MARK: - Merging

    struct MergeItem: Identifiable, Equatable {
        enum State: Equatable { case preparing, ready, failed(String) }

        let id = UUID()
        let url: URL
        let kind: FileKind
        /// Pages to take from this file, e.g. "2-4"; empty for all.
        var pages = ""
        var state = State.preparing
    }

    private struct Prepared {
        /// What it was made from: a different format, page range or file version needs a new one.
        let recipe: String
        let task: Task<Converter.Output, Error>
    }

    @Published private(set) var mergeItems: [MergeItem] = []
    private var prepared: [MergeItem.ID: Prepared] = [:]
    private var pagesEdit: Task<Void, Never>?
    private var mergeTask: Task<Void, Never>?

    /// "Same as originals" keeps types apart, so it needs two files of one type.
    var canMerge: Bool {
        guard !isWorking, mergeItems.count >= 2 else { return false }
        return output != .original || FileKind.allCases.contains { kind in mergeItems.count { $0.kind == kind } >= 2 }
    }

    private func addToMergeList(_ files: [URL], at position: Int?) {
        guard mergeTask == nil else { return }
        if canDismiss { status = .idle }
        let items = files.compactMap { url in FileKind(url).map { MergeItem(url: url, kind: $0) } }
        mergeItems.insert(contentsOf: items, at: min(position ?? mergeItems.count, mergeItems.count))
        items.forEach { prepare($0.id) }
        startHelperIfWorthIt(for: mergeItems.filter { $0.state == .preparing }.map(\.url))
    }

    func moveMergeItems(from source: IndexSet, to destination: Int) {
        guard mergeTask == nil else { return }
        mergeItems.move(fromOffsets: source, toOffset: destination)
    }

    /// One step up (-1) or down (+1), for the arrow buttons.
    func shiftMergeItem(_ id: MergeItem.ID, by step: Int) {
        guard mergeTask == nil, let index = mergeItems.firstIndex(where: { $0.id == id }),
              mergeItems.indices.contains(index + step) else { return }
        mergeItems.swapAt(index, index + step)
    }

    func removeMergeItem(_ id: MergeItem.ID) {
        guard mergeTask == nil else { return }
        mergeItems.removeAll { $0.id == id }
        discardPrepared(id)
    }

    func clearMergeList() {
        guard mergeTask == nil else { return }
        mergeItems.map(\.id).forEach(discardPrepared)
        mergeItems = []
    }

    func setPages(_ text: String, for id: MergeItem.ID) {
        guard let index = mergeItems.firstIndex(where: { $0.id == id }), mergeItems[index].pages != text else { return }
        mergeItems[index].pages = text
        // Wait for a pause in the typing before converting again.
        pagesEdit?.cancel()
        pagesEdit = Task {
            try? await Task.sleep(for: .milliseconds(700))
            if !Task.isCancelled { prepare(id) }
        }
    }

    private func prepareAll() {
        mergeItems.map(\.id).forEach { prepare($0) }
    }

    /// Converts a list item in the background, unless what's there is still right.
    @discardableResult
    private func prepare(_ id: MergeItem.ID) -> Task<Converter.Output, Error>? {
        guard let index = mergeItems.firstIndex(where: { $0.id == id }) else { return nil }
        let item = mergeItems[index]
        let format = output
        let target = format == .original ? item.kind.sameFormat : format
        let pages = target.allowsPageSelection && item.kind != .photo ? item.pages.trimmingCharacters(in: .whitespaces) : ""
        let modified = (try? FileManager.default.attributesOfItem(atPath: item.url.path))?[.modificationDate] as? Date
        let recipe = "\(target.rawValue)|\(pages)|\(modified?.timeIntervalSince1970 ?? 0)"
        if let existing = prepared[id], existing.recipe == recipe { return existing.task }

        discardPrepared(id)
        mergeItems[index].state = .preparing
        let task = Task {
            let selection = pages.isEmpty ? nil : try PageSelection(pages)
            return try await Converter.convert(item.url, to: target, selection: selection, forMerge: true)
        }
        prepared[id] = Prepared(recipe: recipe, task: task)
        Task {
            let result = await task.result
            // Only if it's still the current version of this item.
            guard prepared[id]?.recipe == recipe, let index = mergeItems.firstIndex(where: { $0.id == id }) else { return }
            switch result {
            case .success: mergeItems[index].state = .ready
            case .failure(let error): mergeItems[index].state = .failed(error.localizedDescription)
            }
        }
        return task
    }

    private func discardPrepared(_ id: MergeItem.ID) {
        guard let old = prepared.removeValue(forKey: id) else { return }
        old.task.cancel()
        Task { if let output = try? await old.task.value { output.discard() } }
    }

    func merge() {
        guard canMerge else { return }
        pagesEdit?.cancel()
        let items = mergeItems
        let format = output
        status = .merging(done: 0, total: items.count)
        mergeTask = Task {
            var parts: [MergeItem.ID: Converter.Part] = [:]
            var problems: [String] = []
            for item in items {
                do {
                    guard let output = try await prepare(item.id)?.value else { continue }
                    parts[item.id] = Converter.Part(title: item.url.deletingPathExtension().lastPathComponent, files: output.files,
                                                    isUsersPDF: item.kind == .pdf)
                } catch {
                    problems.append("\(item.url.lastPathComponent): \(error.localizedDescription)")
                }
                status = .merging(done: parts.count, total: items.count)
            }
            // A merged file with something missing is worse than none: nothing is saved, and the list stays.
            guard problems.isEmpty else {
                mergeTask = nil
                announce([], problems: ["Nothing was merged. Remove or fix:"] + problems)
                return
            }

            let groups: [(OutputFormat, [MergeItem])] = format == .original
                ? FileKind.allCases.map { kind in (kind.sameFormat, items.filter { $0.kind == kind }) }.filter { $0.1.count >= 2 }
                : [(format, items)]
            var saved: [URL] = []
            var protected = Set(items.map { Self.key($0.url) })
            for (target, members) in groups {
                do {
                    let title = members[0].url.deletingPathExtension().lastPathComponent + " merged"
                    let output = try await Converter.join(members.compactMap { parts[$0.id] }, as: target, title: title)
                    defer { output.discard() }
                    let file = try Self.place(output, for: members[0].url, named: title, replaceExisting: replaceExisting, protected: protected)
                    saved.append(file)
                    protected.insert(Self.key(file))
                } catch {
                    problems.append(error.localizedDescription)
                }
            }
            if format == .original {
                let single = items.filter { item in items.count { $0.kind == item.kind } == 1 }
                problems += single.map { "\($0.url.lastPathComponent): the only file of its type, so left as it is" }
            }
            mergeTask = nil
            if !saved.isEmpty { clearMergeList() }
            announce(saved, problems: problems)
        }
    }

    // MARK: - Saving

    private var replaceExisting: Bool { UserDefaults.standard.bool(forKey: Settings.replaceExisting) }

    /// APFS ignores case, so names are compared that way too.
    private static func key(_ url: URL) -> String { url.standardizedFileURL.path.lowercased() }

    /// Moves the result next to the original (falling back to Downloads if that folder is read-only).
    /// Never replaces anything in `protected`: the originals, and what this same batch made
    /// (e.g. "Report.doc" + "Report.docx").
    private static func place(_ output: Converter.Output, for source: URL, named name: String? = nil,
                              replaceExisting: Bool, protected: Set<String>) throws -> URL {
        let fm = FileManager.default
        var folder = source.deletingLastPathComponent()
        if !fm.isWritableFile(atPath: folder.path) {
            folder = fm.urls(for: .downloadsDirectory, in: .userDomainMask)[0]
        }

        var baseName = name ?? source.deletingPathExtension().lastPathComponent
        if let pages = output.pages {
            var label = PageSelection.label(for: pages)
            if label.utf8.count > 40 { label = "p\(pages[0])-\(pages[pages.count - 1]) selected" }
            baseName += " (\(label))"
        }
        if output.isSearchableCopy { baseName += " (searchable)" }

        // Several images go in a folder of their own.
        if output.files.count > 1 {
            let destination = free(baseName + " images", nil, in: folder)
            try fm.createDirectory(at: destination, withIntermediateDirectories: false)
            for file in output.files { try fm.moveItem(at: file, to: destination.appendingPathComponent(file.lastPathComponent)) }
            return destination
        }

        guard let file = output.files.first else { throw Converter.Failure(message: "Nothing was made from this file") }
        let ext = file.pathExtension
        var destination = folder.appendingPathComponent(baseName).appendingPathExtension(ext)
        if fm.fileExists(atPath: destination.path) {
            if replaceExisting && !protected.contains(key(destination)) {
                // Stage on the destination's volume first so the swap also works on external drives.
                let scratch = try fm.url(for: .itemReplacementDirectory, in: .userDomainMask,
                                         appropriateFor: destination, create: true)
                defer { try? fm.removeItem(at: scratch) }
                let staged = scratch.appendingPathComponent(destination.lastPathComponent)
                try fm.moveItem(at: file, to: staged)
                _ = try fm.replaceItemAt(destination, withItemAt: staged)
                return destination
            }
            destination = free(baseName, ext, in: folder)
        }
        try fm.moveItem(at: file, to: destination)
        return destination
    }

    /// "Name", or "Name 2", "Name 3"… if that's taken.
    private static func free(_ baseName: String, _ ext: String?, in folder: URL) -> URL {
        func candidate(_ name: String) -> URL {
            let url = folder.appendingPathComponent(name)
            return ext.map(url.appendingPathExtension) ?? url
        }
        var url = candidate(baseName)
        var n = 2
        while FileManager.default.fileExists(atPath: url.path) {
            url = candidate("\(baseName) \(n)")
            n += 1
        }
        return url
    }
}
