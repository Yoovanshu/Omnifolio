import Foundation

/// Converts documents with the LibreOffice engine bundled inside the app, so Word isn't needed.
///
/// A warm engine process answers in well under a second. The engine looks after itself:
/// - it starts in the background when the app opens or a file hovers over the window;
/// - a crashed or wedged process is replaced and the job retried once;
/// - if the warm engine can't be used at all, a one-off `soffice --convert-to` run takes over;
/// - it stops by itself after a quiet period to give its memory back.
actor ConversionEngine {
    static let shared = ConversionEngine(profile: EnginePaths.profile, idleTimeout: .seconds(15 * 60))
    /// A second engine that only big batches start (see `EnginePool`); it goes away soon after.
    static let helper = ConversionEngine(profile: EnginePaths.helperProfile, idleTimeout: .seconds(60))

    struct Output: Sendable {
        /// A PDF in a temporary folder; the caller moves or deletes it.
        let pdf: URL
        /// The pages that were kept when a custom selection was used (nil: the whole document).
        let pages: [Int]?
    }

    struct Failure: LocalizedError {
        let message: String
        var errorDescription: String? { message }
    }

    private var server: EngineServer?
    private var starting: Task<EngineServer, Error>?
    private var idleStop: Task<Void, Never>?
    /// One job at a time: the engine holds a single open document, so jobs must never interleave.
    private var isBusy = false
    private var waiting: [CheckedContinuation<Void, Never>] = []

    private let profile: URL
    private let idleTimeout: Duration

    private init(profile: URL, idleTimeout: Duration) {
        self.profile = profile
        self.idleTimeout = idleTimeout
    }

    /// Leftovers from an earlier run that was interrupted.
    /// Only old entries go: another copy of the app may be mid-conversion in the same folder.
    nonisolated static func cleanWorkDir() {
        let fm = FileManager.default
        let cutoff = Date().addingTimeInterval(-6 * 3600)
        let entries = (try? fm.contentsOfDirectory(at: EnginePaths.workDir, includingPropertiesForKeys: [.contentModificationDateKey])) ?? []
        for entry in entries {
            let modified = (try? entry.resourceValues(forKeys: [.contentModificationDateKey]))?.contentModificationDate ?? .distantPast
            if modified < cutoff { try? fm.removeItem(at: entry) }
        }
    }

    // MARK: - Public

    /// Starts the engine ahead of the first drop. Never throws: the first real job reports any problem.
    func prewarm() async {
        cancelIdleStop()
        _ = try? await readyServer()
        scheduleIdleStop()
    }

    /// Loads what the first PowerPoint file needs, but only if nothing is waiting: it must never delay a real job.
    func warmPowerPoint() async {
        guard !isBusy, let server, await server.isAlive, !isBusy else { return }
        await acquire()
        defer { release() }
        _ = try? await server.send("warm", timeout: .seconds(60))
    }

    /// True once the engine can take a job right away.
    var isReady: Bool { get async { if let server { await server.isAlive } else { false } } }

    /// A Word or PowerPoint document as a PDF.
    func convert(_ source: URL, selection: PageSelection?) async throws -> Output {
        try await withJob(source) { server, input, token in
            try await self.exportPDF(server, input, title: source.deletingPathExtension().lastPathComponent,
                                     token: token, selection: selection)
        } fallback: { input, token in
            try await self.convertOneShot(input, token: token, selection: selection)
        }
    }

    /// The document in Office's current format: "docx" from the Word family; "pptx" from the PowerPoint family or a PDF.
    func save(_ source: URL, as format: String) async throws -> URL {
        try await withJob(source) { server, input, token in
            try await server.send("load", path: input.path, name: source.deletingPathExtension().lastPathComponent, timeout: .seconds(180))
            let output = EnginePaths.workDir.appendingPathComponent("\(token).\(format)")
            try await server.send("save", path: output.path, format: format, timeout: .seconds(600))
            guard FileManager.default.fileExists(atPath: output.path) else { throw Failure(message: "The engine didn’t produce a file") }
            return output
        }
    }

    /// The text, tables and pictures of a presentation, as a spec for `ooxml_build.py` in a new temporary folder.
    func extract(_ source: URL) async throws -> URL {
        try await withJob(source) { server, input, token in
            try await server.send("load", path: input.path, name: source.deletingPathExtension().lastPathComponent, timeout: .seconds(180))
            let folder = EnginePaths.workDir.appendingPathComponent("extract-\(token)", isDirectory: true)
            try FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true)
            try await server.send("extract", path: folder.path, timeout: .seconds(600))
            return folder
        }
    }

    /// Runs one job on the warm engine: waits its turn, copies the file, and replaces a broken engine once.
    private func withJob<T: Sendable>(_ source: URL,
                                      _ job: (EngineServer, _ input: URL, _ token: String) async throws -> T,
                                      fallback: ((_ input: URL, _ token: String) async throws -> T)? = nil) async throws -> T {
        cancelIdleStop()
        await acquire()
        defer { release(); scheduleIdleStop() }

        let fm = FileManager.default
        try fm.createDirectory(at: EnginePaths.workDir, withIntermediateDirectories: true)
        let token = UUID().uuidString
        let input = EnginePaths.workDir.appendingPathComponent("in-\(token).\(source.pathExtension.lowercased())")
        defer { try? fm.removeItem(at: input) }
        try coordinatedCopy(from: source, to: input)

        var lastFailure: Error?
        for _ in 0..<2 {
            do {
                let server = try await readyServer()
                do {
                    return try await job(server, input, token)
                } catch {
                    _ = try? await server.send("close", timeout: .seconds(10))
                    throw error
                }
            } catch let failure as EngineServer.Failure {
                switch failure {
                case .remote(let message):
                    throw Failure(message: message)           // the document's own problem: retrying won't help
                case .timedOut:
                    await discardServer()
                    throw Failure(message: "This document took too long to convert. Try again, or split it into smaller parts.")
                case .crashed, .stopped, .launch:
                    lastFailure = failure                      // the engine's problem: replace it and try again
                    await discardServer()
                }
            }
        }

        // The warm engine couldn't be used twice in a row; try a plain one-off conversion.
        do {
            if let fallback { return try await fallback(input, token) }
        } catch let error as Failure {
            throw error
        } catch {}
        if case let EngineServer.Failure.launch(message)? = lastFailure as? EngineServer.Failure { throw Failure(message: message) }
        throw Failure(message: "The conversion engine isn’t working. Quit and reopen Word to PDF, or reinstall it.")
    }

    /// Runs a tiny built-in document through the whole pipeline; used by "Test Conversion Engine…".
    func selfTest() async -> (ok: Bool, message: String) {
        guard let sample = Bundle.main.url(forResource: "SelfTest", withExtension: "docx") else {
            return (false, "The test document is missing from the app.")
        }
        let started = Date()
        do {
            let output = try await convert(sample, selection: nil)
            defer { try? FileManager.default.removeItem(at: output.pdf) }
            let pages = try PDFTools.pageCount(of: output.pdf)
            let seconds = Date().timeIntervalSince(started)
            return (pages > 0, String(format: "Converted a test document to a %d-page PDF in %.1f seconds.", pages, seconds))
        } catch {
            return (false, error.localizedDescription)
        }
    }

    func shutdown() async { await discardServer() }

    // MARK: - Warm path

    private func exportPDF(_ server: EngineServer, _ input: URL, title: String, token: String, selection: PageSelection?) async throws -> Output {
        let loaded = try await server.send("load", path: input.path, name: title, timeout: .seconds(180))
        var pages: [Int]?
        var range: String?
        if let selection {
            let chosen = try selection.pages(in: loaded.pages ?? 0)
            if chosen.count != loaded.pages {
                pages = chosen
                range = PageSelection.rangeString(for: chosen)
            }
        }
        let pdf = EnginePaths.workDir.appendingPathComponent("\(token).pdf")
        try await server.send("export", path: pdf.path, range: range, timeout: .seconds(600))
        // (The engine closes the document itself right after exporting; nothing to wait for here.)
        guard FileManager.default.fileExists(atPath: pdf.path) else { throw Failure(message: "The engine didn’t produce a PDF") }
        return Output(pdf: pdf, pages: pages)
    }

    private func readyServer() async throws -> EngineServer {
        if let server, await server.isAlive { return server }
        server = nil
        if let starting { return try await starting.value }
        let task = Task { [profile] in try await EngineServer.launch(profile: profile) }
        starting = task
        defer { starting = nil }
        let launched = try await task.value
        server = launched
        return launched
    }

    private func discardServer() async {
        let old = server
        server = nil
        await old?.stop()
    }

    // MARK: - One job at a time

    private func acquire() async {
        if isBusy {
            await withCheckedContinuation { waiting.append($0) }   // the lock is handed over, not released
        } else {
            isBusy = true
        }
    }

    private func release() {
        if waiting.isEmpty { isBusy = false } else { waiting.removeFirst().resume() }
    }

    // MARK: - Idle shutdown

    private func scheduleIdleStop() {
        idleStop?.cancel()
        idleStop = Task {
            try? await Task.sleep(for: idleTimeout)
            guard !Task.isCancelled else { return }
            if isBusy { scheduleIdleStop(); return }      // a long job is still running
            await discardServer()
        }
    }

    private func cancelIdleStop() {
        idleStop?.cancel()
        idleStop = nil
    }

    // MARK: - Fallback: one-off conversion

    /// `soffice --convert-to pdf`, with its own profile so it can't collide with a half-dead warm engine.
    private func convertOneShot(_ input: URL, token: String, selection: PageSelection?) async throws -> Output {
        guard EnginePaths.isInstalled else {
            throw Failure(message: "The conversion engine is missing from the app. Reinstall Word to PDF.")
        }
        let fm = FileManager.default
        try fm.createDirectory(at: EnginePaths.oneShotProfile, withIntermediateDirectories: true)
        let outDir = EnginePaths.workDir.appendingPathComponent("oneshot-\(token)", isDirectory: true)
        try fm.createDirectory(at: outDir, withIntermediateDirectories: true)
        defer { try? fm.removeItem(at: outDir) }

        let options = [
            "UseTaggedPDF", "ExportBookmarks", "ExportBookmarksToPDFDestination", "ConvertOOoTargetToPDFTarget",
        ].map { "\"\($0)\":{\"type\":\"boolean\",\"value\":\"true\"}" }.joined(separator: ",")

        let process = Process()
        process.executableURL = EnginePaths.soffice
        process.arguments = [
            "-env:UserInstallation=" + EnginePaths.oneShotProfile.absoluteString,
            "--headless", "--invisible", "--nologo", "--norestore", "--nodefault", "--nolockcheck",
            "--convert-to", "pdf:\(FileKind(input) == .powerPoint ? "impress" : "writer")_pdf_Export:{\(options)}",
            "--outdir", outDir.path, input.path,
        ]
        process.standardOutput = FileHandle.nullDevice
        process.standardError = FileHandle.nullDevice
        try await Self.run(process, timeout: .seconds(300))

        let produced = outDir.appendingPathComponent(input.deletingPathExtension().lastPathComponent + ".pdf")
        guard fm.fileExists(atPath: produced.path) else { throw Failure(message: "The engine couldn’t convert this document") }
        let pdf = EnginePaths.workDir.appendingPathComponent("\(token).pdf")
        try? fm.removeItem(at: pdf)      // a half-written file from a failed warm attempt
        try fm.moveItem(at: produced, to: pdf)

        guard let selection else { return Output(pdf: pdf, pages: nil) }
        let chosen = try selection.pages(in: try PDFTools.pageCount(of: pdf))
        try PDFTools.keepPages(chosen, of: pdf)
        return Output(pdf: pdf, pages: chosen)
    }

    private static func run(_ process: Process, timeout: Duration) async throws {
        try await withCheckedThrowingContinuation { (continuation: CheckedContinuation<Void, Error>) in
            process.terminationHandler = { _ in continuation.resume() }
            do { try process.run() } catch {
                process.terminationHandler = nil
                continuation.resume(throwing: Failure(message: "Couldn’t start the conversion engine (\(error.localizedDescription))"))
                return
            }
            DispatchQueue.global().asyncAfter(deadline: .now() + .seconds(Int(timeout.components.seconds))) {
                guard process.isRunning else { return }
                process.terminate()
                DispatchQueue.global().asyncAfter(deadline: .now() + 10) {
                    if process.isRunning { kill(process.processIdentifier, SIGKILL) }
                }
            }
        }
    }
}

/// Copies through NSFileCoordinator so iCloud Drive / Dropbox placeholders are downloaded first.
func coordinatedCopy(from source: URL, to destination: URL) throws {
    var coordinationError: NSError?
    var copyError: Error?
    NSFileCoordinator().coordinate(readingItemAt: source, options: [], error: &coordinationError) { url in
        do { try FileManager.default.copyItem(at: url, to: destination) } catch { copyError = error }
    }
    if let error = coordinationError ?? copyError {
        throw ConversionEngine.Failure(message: "Couldn’t read the file (\(error.localizedDescription))")
    }
}

/// Hands jobs to the main engine, and to the helper once a big batch has got it running.
actor EnginePool {
    static let shared = EnginePool()

    private var load = [0, 0]                 // jobs handed to the main engine and to the helper
    private var helperStart: Task<Void, Never>?

    /// Two engines halve the time of a batch, but each takes a few hundred MB, so smaller Macs stay with one.
    private static let canRunTwo = ProcessInfo.processInfo.physicalMemory >= 8_000_000_000

    /// Call when several documents are waiting. The helper joins in as soon as it's up; nothing waits for it.
    func expectBatch() {
        guard Self.canRunTwo, helperStart == nil else { return }
        helperStart = Task {
            await ConversionEngine.helper.prewarm()
            helperStart = nil
        }
    }

    func run<T: Sendable>(_ job: @Sendable (ConversionEngine) async throws -> T) async throws -> T {
        var index = 0
        if load[0] > 0, load[1] < load[0], await ConversionEngine.helper.isReady { index = 1 }
        load[index] += 1
        defer { load[index] -= 1 }
        return try await job(index == 0 ? .shared : .helper)
    }
}
