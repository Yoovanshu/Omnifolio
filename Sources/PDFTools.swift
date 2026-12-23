import PDFKit

enum PDFTools {
    struct Failure: LocalizedError {
        let message: String
        var errorDescription: String? { message }
    }

    static func pageCount(of url: URL) throws -> Int {
        guard let doc = PDFDocument(url: url) else { throw Failure(message: "Couldn’t read this PDF") }
        return doc.pageCount
    }

    /// Keeps only `pages` (1-based, sorted). Pages are removed from the PDF rather than copied into
    /// a new one, so hyperlinks, exact page sizes, fonts, metadata and bookmarks carry over.
    /// (PDFKit's rewrite drops the accessibility tag tree; full-document exports are never rewritten.)
    static func keepPages(_ pages: [Int], of url: URL) throws {
        guard let doc = PDFDocument(url: url) else { throw Failure(message: "Couldn’t read this PDF") }
        let keep = Set(pages.map { $0 - 1 })
        let removed = Set((0..<doc.pageCount).filter { !keep.contains($0) })
        guard !removed.isEmpty else { return }

        if let root = doc.outlineRoot { prune(root, in: doc, removing: removed) }
        for index in removed.sorted(by: >) { doc.removePage(at: index) }

        // Write beside the source and swap, since PDFKit may still be reading the original lazily.
        let temp = url.deletingLastPathComponent().appendingPathComponent(UUID().uuidString + ".pdf")
        guard doc.write(to: temp) else { throw Failure(message: "Couldn’t save the selected pages") }
        _ = try FileManager.default.replaceItemAt(url, withItemAt: temp)
    }

    /// Drops bookmarks that point at removed pages. A parent whose own page was removed but which
    /// still has surviving children is re-pointed at its first child.
    private static func prune(_ item: PDFOutline, in doc: PDFDocument, removing removed: Set<Int>) {
        for i in stride(from: item.numberOfChildren - 1, through: 0, by: -1) {
            guard let child = item.child(at: i) else { continue }
            prune(child, in: doc, removing: removed)

            let destination = child.destination ?? (child.action as? PDFActionGoTo)?.destination
            let pointsAtRemovedPage: Bool
            if let page = destination?.page {
                pointsAtRemovedPage = removed.contains(doc.index(for: page))
            } else {
                pointsAtRemovedPage = child.action == nil   // no target at all; keep URL/other actions
            }
            guard pointsAtRemovedPage else { continue }

            if child.numberOfChildren == 0 {
                child.removeFromParent()
            } else if let first = child.child(at: 0) {
                child.action = nil
                child.destination = first.destination ?? (first.action as? PDFActionGoTo)?.destination
            }
        }
    }
}
