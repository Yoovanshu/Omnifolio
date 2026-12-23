import Foundation
import UniformTypeIdentifiers

/// The kinds of file the app takes in.
enum FileKind: String, Sendable, CaseIterable {
    case word, powerPoint, photo, pdf

    static let wordExtensions: Set<String> = ["doc", "docx", "docm", "dot", "dotx", "dotm", "rtf", "odt"]
    static let powerPointExtensions: Set<String> = ["ppt", "pptx", "pptm", "pps", "ppsx", "ppsm", "pot", "potx", "potm", "odp"]

    /// nil: not something the app can convert (or one of Office's "~$" lock files).
    init?(_ url: URL) {
        guard !url.lastPathComponent.hasPrefix("~$") else { return nil }
        let ext = url.pathExtension.lowercased()
        if Self.wordExtensions.contains(ext) { self = .word }
        else if Self.powerPointExtensions.contains(ext) { self = .powerPoint }
        else if ext == "pdf" { self = .pdf }
        else if PhotoTools.isPhoto(url) { self = .photo }
        else { return nil }
    }

    /// Needs LibreOffice for every output.
    var isOffice: Bool { self == .word || self == .powerPoint }

    /// For the file picker.
    static var contentTypes: [UTType] {
        (wordExtensions.union(powerPointExtensions)).sorted().compactMap { UTType(filenameExtension: $0) } + [.pdf, .image]
    }

    /// The output that keeps this kind of file what it is.
    var sameFormat: OutputFormat {
        switch self {
        case .word: .word
        case .powerPoint: .powerPoint
        case .photo: .images
        case .pdf: .pdf
        }
    }
}

/// What the user wants to get.
enum OutputFormat: String, Sendable, CaseIterable, Identifiable {
    case pdf, word, powerPoint, images
    /// Merging only: one merged file for each type of file in the list.
    case original

    var id: Self { self }

    var title: String {
        switch self {
        case .pdf: "PDF"
        case .word: "Word"
        case .powerPoint: "PowerPoint"
        case .images: "Images (JPG)"
        case .original: "Same as originals"
        }
    }

    var fileExtension: String {
        switch self {
        case .pdf, .original: "pdf"
        case .word: "docx"
        case .powerPoint: "pptx"
        case .images: "jpg"
        }
    }

    /// Word and PowerPoint files have no fixed pages to pick from.
    var allowsPageSelection: Bool { self == .pdf || self == .images }
}
