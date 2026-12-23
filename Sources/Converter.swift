import Foundation
import PDFKit

/// Turns any supported file into any output, and joins the results when merging.
/// Everything happens in temporary folders; `ConversionQueue` puts the finished files where they belong.
enum Converter {
    /// Finished files in a temporary folder of their own; whoever receives this deletes the folder.
    struct Output: Sendable {
        let folder: URL
        let files: [URL]
        /// The pages that were kept when a custom selection was used (nil: the whole document).
        var pages: [Int]?
        /// The source was a PDF already and only gained a text layer.
        var isSearchableCopy = false

        func discard() { try? FileManager.default.removeItem(at: folder) }
    }

    typealias Failure = ToolRunner.Failure

    /// Resolution of pages saved as images: sharp on screen and in print, still a reasonable size.
    private static let imageDPI: CGFloat = 200

    // MARK: - One file

    /// `forMerge`: a file that already has the wanted format is passed through instead of being refused.
    @concurrent static func convert(_ source: URL, to format: OutputFormat, selection: PageSelection?, forMerge: Bool = false) async throws -> Output {
        guard let kind = FileKind(source) else { throw Failure(message: "This type of file isn’t supported.") }
        // Documents share the engines, photos the processor; neither waits for the other.
        return try await (kind.isOffice ? Slots.documents : Slots.photos).run {
            let folder = try newFolder()
            do {
                switch format {
                case .pdf: return try await makePDF(source, kind, selection, forMerge, folder)
                case .word: return try await makeWord(source, kind, forMerge, folder)
                case .powerPoint: return try await makePowerPoint(source, kind, forMerge, folder)
                case .images: return try await makeImages(source, kind, selection, forMerge, folder)
                case .original: return try await makeOriginal(source, kind, selection, folder)
                }
            } catch {
                try? FileManager.default.removeItem(at: folder)
                throw error
            }
        }
    }

    private static func makePDF(_ source: URL, _ kind: FileKind, _ selection: PageSelection?, _ forMerge: Bool, _ folder: URL) async throws -> Output {
        let pdf = folder.appendingPathComponent("document.pdf")
        var pages: [Int]?
        switch kind {
        case .word, .powerPoint:
            let output = try await EnginePool.shared.run { try await $0.convert(source, selection: selection) }
            try FileManager.default.moveItem(at: output.pdf, to: pdf)
            pages = output.pages
        case .photo:
            let photo = try localCopy(source, in: folder)
            try await PhotoTools.makePDF(from: photo, title: name(source), to: pdf)
            pages = try select(selection, in: pdf)
            return Output(folder: folder, files: [pdf], pages: pages)       // the text layer is already in it
        case .pdf:
            try coordinatedCopy(from: source, to: pdf)
            try checkReadable(pdf)
            pages = try select(selection, in: pdf)
        }
        let addedText = try await PageImages.addMissingText(to: pdf, in: folder)
        if kind == .pdf, pages == nil, !addedText, !forMerge {
            throw Failure(message: "This is already a PDF, and its text can be selected. Choose another format, or turn on Merge.")
        }
        return Output(folder: folder, files: [pdf], pages: pages, isSearchableCopy: kind == .pdf && pages == nil)
    }

    private static func makeWord(_ source: URL, _ kind: FileKind, _ forMerge: Bool, _ folder: URL) async throws -> Output {
        let docx = folder.appendingPathComponent(name(source) + ".docx")   // merging uses the name
        switch kind {
        case .word:
            switch source.pathExtension.lowercased() {
            case "docx":
                guard forMerge else { throw Failure(message: "This is already a Word file (.docx).") }
                try coordinatedCopy(from: source, to: docx)
            case "docm", "dotx", "dotm":                     // the same format inside: only the wrapper changes
                try await ToolRunner.run("ooxml_merge", ["docx", docx.path, localCopy(source, in: folder).path])
            default:
                let saved = try await EnginePool.shared.run { try await $0.save(source, as: "docx") }
                try FileManager.default.moveItem(at: saved, to: docx)
            }
        case .powerPoint:
            let spec = try await EnginePool.shared.run { try await $0.extract(source) }
            defer { try? FileManager.default.removeItem(at: spec) }
            try await ToolRunner.run("ooxml_build", ["build-docx", spec.appendingPathComponent("spec.json").path, docx.path])
        case .photo:
            let blocks = try await PhotoTools.documentBlocks(from: localCopy(source, in: folder), in: folder)
            try await ToolRunner.run("ooxml_build", "build-docx", spec: DocSpec(title: name(source), blocks: blocks), in: folder, output: docx)
        case .pdf:
            let pdf = try localCopy(source, in: folder)
            try checkReadable(pdf)
            let blocks = try await PageImages.documentBlocks(fromPDF: pdf, pages: nil, in: folder)
            try await ToolRunner.run("ooxml_build", "build-docx", spec: DocSpec(title: name(source), blocks: blocks), in: folder, output: docx)
        }
        return Output(folder: folder, files: [docx])
    }

    private static func makePowerPoint(_ source: URL, _ kind: FileKind, _ forMerge: Bool, _ folder: URL) async throws -> Output {
        let pptx = folder.appendingPathComponent(name(source) + ".pptx")     // merging uses the name
        switch kind {
        case .powerPoint:
            switch source.pathExtension.lowercased() {
            case "pptx":
                guard forMerge else { throw Failure(message: "This is already a PowerPoint file (.pptx).") }
                try coordinatedCopy(from: source, to: pptx)
            case "pptm", "ppsx", "ppsm", "potx", "potm":
                try await ToolRunner.run("ooxml_merge", ["pptx", pptx.path, localCopy(source, in: folder).path])
            default:
                let saved = try await EnginePool.shared.run { try await $0.save(source, as: "pptx") }
                try FileManager.default.moveItem(at: saved, to: pptx)
            }
        case .word:
            // Laid out as pages first, so every slide looks like its page; the text stays editable.
            let titled = folder.appendingPathComponent(name(source)).appendingPathExtension("pdf")
            let output = try await EnginePool.shared.run { try await $0.convert(source, selection: nil) }
            try FileManager.default.moveItem(at: output.pdf, to: titled)
            let saved = try await EnginePool.shared.run { try await $0.save(titled, as: "pptx") }
            try FileManager.default.moveItem(at: saved, to: pptx)
        case .pdf:
            let pdf = try localCopy(source, in: folder)
            try checkReadable(pdf)
            let saved = try await EnginePool.shared.run { try await $0.save(pdf, as: "pptx") }
            try FileManager.default.moveItem(at: saved, to: pptx)
        case .photo:
            let slides = try PhotoTools.slideImages(from: localCopy(source, in: folder), in: folder)
            let isPortrait = slides.allSatisfy { $0.height_pt > $0.width_pt }
            let spec = SlideSpec(title: name(source), width_pt: isPortrait ? 540 : 960, height_pt: isPortrait ? 960 : 540, slides: slides)
            try await ToolRunner.run("ooxml_build", "build-pptx", spec: spec, in: folder, output: pptx)
        }
        return Output(folder: folder, files: [pptx])
    }

    private static func makeImages(_ source: URL, _ kind: FileKind, _ selection: PageSelection?, _ forMerge: Bool, _ folder: URL) async throws -> Output {
        if kind == .photo {
            if !forMerge, ["jpg", "jpeg"].contains(source.pathExtension.lowercased()) {
                throw Failure(message: "This is already a JPG.")
            }
            let files = try PhotoTools.makeJPEGs(from: localCopy(source, in: folder), in: folder, baseName: name(source))
            return Output(folder: folder, files: files)
        }
        let pdf = folder.appendingPathComponent("document.pdf")
        var pages: [Int]?
        if kind == .pdf {
            try coordinatedCopy(from: source, to: pdf)
            try checkReadable(pdf)
            if let selection { pages = try selection.pages(in: PDFTools.pageCount(of: pdf)) }
        } else {
            let output = try await EnginePool.shared.run { try await $0.convert(source, selection: selection) }
            try FileManager.default.moveItem(at: output.pdf, to: pdf)
        }
        let files = try await PageImages.render(pdf, pages: pages, dpi: imageDPI, in: folder, baseName: name(source))
        return Output(folder: folder, files: files, pages: pages)
    }

    private static func makeOriginal(_ source: URL, _ kind: FileKind, _ selection: PageSelection?, _ folder: URL) async throws -> Output {
        switch kind {
        case .word: try await makeWord(source, kind, true, folder)
        case .powerPoint: try await makePowerPoint(source, kind, true, folder)
        case .photo: try await makeImages(source, kind, nil, true, folder)
        case .pdf: try await makePDF(source, kind, selection, true, folder)
        }
    }

    // MARK: - Merging

    struct Part: Sendable {
        let title: String
        let files: [URL]
        /// Comes straight from the user, so it may be a kind of PDF the joiner can't read as it is.
        let isUsersPDF: Bool
    }

    /// Joins parts that all have `format` already, in order.
    @concurrent static func join(_ parts: [Part], as format: OutputFormat, title: String) async throws -> Output {
        let folder = try newFolder()
        let output = folder.appendingPathComponent("merged").appendingPathExtension(format.fileExtension)
        do {
            let files = parts.flatMap(\.files)
            switch format {
            case .pdf, .original: try await joinPDFs(parts, title: title, in: folder, to: output)
            case .word: try await ToolRunner.run("ooxml_merge", ["docx", output.path] + files.map(\.path))
            case .powerPoint: try await ToolRunner.run("ooxml_merge", ["pptx", output.path] + files.map(\.path))
            case .images: try PageImages.stitch(files, to: output)
            }
            return Output(folder: folder, files: [output])
        } catch {
            try? FileManager.default.removeItem(at: folder)
            throw error
        }
    }

    private static func joinPDFs(_ parts: [Part], title: String, in folder: URL, to output: URL) async throws {
        struct Spec: Encodable {
            struct File: Encodable { let path: String; let title: String }
            let title: String
            let files: [File]
        }
        func spec(_ parts: [Part]) -> Spec {
            Spec(title: title, files: parts.flatMap { part in part.files.map { .init(path: $0.path, title: part.title) } })
        }
        do {
            try await ToolRunner.run("pdf_tools", "merge", spec: spec(parts), in: folder, output: output)
        } catch {
            // An unusual or damaged PDF among the user's own: let PDFKit write clean copies of those, then try again.
            guard parts.contains(where: \.isUsersPDF) else { throw error }
            let cleaned = try parts.map { part in
                guard part.isUsersPDF else { return part }
                return Part(title: part.title, files: try part.files.map { file in
                    let copy = folder.appendingPathComponent(UUID().uuidString + ".pdf")
                    guard let document = PDFDocument(url: file), document.write(to: copy) else {
                        throw Failure(message: "“\(part.title)” looks damaged and couldn’t be merged.")
                    }
                    return copy
                }, isUsersPDF: true)
            }
            try await ToolRunner.run("pdf_tools", "merge", spec: spec(cleaned), in: folder, output: output)
        }
    }

    // MARK: - Helpers

    private struct DocSpec: Encodable { let title: String; let blocks: [DocBlock] }
    private struct SlideSpec: Encodable { let title: String; let width_pt, height_pt: Double; let slides: [SlideImage] }

    private static func name(_ url: URL) -> String { url.deletingPathExtension().lastPathComponent }

    private static func newFolder() throws -> URL {
        let folder = EnginePaths.workDir.appendingPathComponent("job-" + UUID().uuidString, isDirectory: true)
        try FileManager.default.createDirectory(at: folder, withIntermediateDirectories: true)
        return folder
    }

    private static func localCopy(_ source: URL, in folder: URL) throws -> URL {
        let copy = folder.appendingPathComponent("~input").appendingPathExtension(source.pathExtension.lowercased())
        try coordinatedCopy(from: source, to: copy)
        return copy
    }

    /// Trims `pdf` to the selected pages; nil if that's all of them.
    private static func select(_ selection: PageSelection?, in pdf: URL) throws -> [Int]? {
        guard let selection else { return nil }
        let count = try PDFTools.pageCount(of: pdf)
        let pages = try selection.pages(in: count)
        guard pages.count != count else { return nil }
        try PDFTools.keepPages(pages, of: pdf)
        return pages
    }

    private static func checkReadable(_ pdf: URL) throws {
        guard let document = PDFDocument(url: pdf), document.isLocked || document.pageCount > 0 else {
            throw Failure(message: "This PDF looks damaged and couldn’t be opened.")
        }
        if document.isLocked { throw Failure(message: "This PDF is password-protected.") }
        if document.isEncrypted, !(document.allowsDocumentAssembly && document.allowsCopying) {
            throw Failure(message: "This PDF’s author doesn’t allow changing or copying it.")
        }
    }
}

/// Limits how many jobs of one sort run at once; the rest wait in order.
actor Slots {
    /// One job per engine, plus one so the next document is ready the moment an engine is free.
    static let documents = Slots(2)
    static let photos = Slots(3)

    private var free: Int
    private var waiting: [CheckedContinuation<Void, Never>] = []

    init(_ count: Int) { free = count }

    nonisolated func run<T: Sendable>(_ job: @Sendable () async throws -> T) async throws -> T {
        await take()
        do {
            try Task.checkCancellation()        // removed from the merge list while it was waiting
            let result = try await job()
            await give()
            return result
        } catch {
            await give()
            throw error
        }
    }

    private func take() async {
        if free > 0 { free -= 1 } else { await withCheckedContinuation { waiting.append($0) } }
    }

    private func give() {
        if waiting.isEmpty { free += 1 } else { waiting.removeFirst().resume() }
    }
}
