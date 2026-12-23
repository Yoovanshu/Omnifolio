import Foundation

/// A page selection such as `1-3, 5, 8-` (1-based, open-ended ranges allowed).
/// Pages are always emitted in document order with duplicates removed, like Word's own print dialog.
struct PageSelection: Equatable {
    enum Part: Equatable {
        case single(Int)
        case range(Int?, Int?)   // nil bound = start / end of document
    }

    struct ParseError: LocalizedError {
        let message: String
        var errorDescription: String? { message }
    }

    let parts: [Part]

    init(_ text: String) throws {
        let normalized = text
            .replacingOccurrences(of: "–", with: "-")
            .replacingOccurrences(of: "—", with: "-")
            .replacingOccurrences(of: ";", with: ",")
        var parts: [Part] = []

        for rawToken in normalized.split(separator: ",") {
            let token = rawToken.trimmingCharacters(in: .whitespaces)
            if token.isEmpty { continue }

            if token.contains("-") {
                let bounds = token.split(separator: "-", omittingEmptySubsequences: false)
                    .map { $0.trimmingCharacters(in: .whitespaces) }
                guard bounds.count == 2, !(bounds[0].isEmpty && bounds[1].isEmpty) else {
                    throw ParseError(message: "“\(token)” isn’t a valid range")
                }
                let lo = try Self.page(bounds[0], in: token)
                let hi = try Self.page(bounds[1], in: token)
                if let lo, let hi, lo > hi {
                    parts.append(.range(hi, lo))
                } else {
                    parts.append(.range(lo, hi))
                }
            } else {
                // "1 3 5" is treated the same as "1, 3, 5"
                for word in token.split(whereSeparator: \.isWhitespace) {
                    guard let n = try Self.page(String(word), in: token) else { continue }
                    parts.append(.single(n))
                }
            }
        }

        guard !parts.isEmpty else { throw ParseError(message: "Enter pages, e.g. 1-3, 5, 8-") }
        self.parts = parts
    }

    private static func page(_ s: String, in token: String) throws -> Int? {
        if s.isEmpty { return nil }
        guard let n = Int(s), n >= 1 else {
            throw ParseError(message: "“\(token)” isn’t a valid page")
        }
        return n
    }

    /// Resolves to sorted, unique 1-based page numbers for a document with `pageCount` pages.
    func pages(in pageCount: Int) throws -> [Int] {
        var set = Set<Int>()
        for part in parts {
            switch part {
            case .single(let n):
                guard n <= pageCount else { throw outOfRange(n, pageCount) }
                set.insert(n)
            case .range(let lo, let hi):
                let start = lo ?? 1
                let end = hi ?? pageCount
                guard start <= pageCount else { throw outOfRange(start, pageCount) }
                guard end <= pageCount else { throw outOfRange(end, pageCount) }
                set.formUnion(start...end)
            }
        }
        return set.sorted()
    }

    private func outOfRange(_ n: Int, _ count: Int) -> ParseError {
        ParseError(message: "Page \(n) doesn’t exist — the document has \(count) page\(count == 1 ? "" : "s")")
    }

    /// Compact label for file names, e.g. "p1-3,5,8-12".
    static func label(for pages: [Int]) -> String { "p" + rangeString(for: pages) }

    /// The page list as ranges, e.g. [1,2,3,5,8,9] → "1-3,5,8-9"; also the engine's page-range syntax.
    static func rangeString(for pages: [Int]) -> String {
        var runs: [String] = []
        var i = 0
        while i < pages.count {
            var j = i
            while j + 1 < pages.count, pages[j + 1] == pages[j] + 1 { j += 1 }
            runs.append(i == j ? "\(pages[i])" : "\(pages[i])-\(pages[j])")
            i = j + 1
        }
        return runs.joined(separator: ",")
    }
}
