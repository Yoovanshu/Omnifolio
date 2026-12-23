import ImageIO
import PDFKit
import UniformTypeIdentifiers

/// PDF pages as pictures: for image output, for reading them back into Word, and for giving scans a text layer.
enum PageImages {
    private static let maxPagePixels = 60_000_000.0
    private static let maxHeight = 65_000.0
    private static let recognisedAtOnce = 3
    private static let maxStitchPixels = 250_000_000.0

    private static var unreadable: ToolRunner.Failure { .init(message: "Couldn’t read this PDF.") }
    private static var unwritable: ToolRunner.Failure { .init(message: "Couldn’t save the picture. Check the disk space.") }

    static func render(_ pdf: URL, pages: [Int]?, dpi: CGFloat, in folder: URL, baseName: String) async throws -> [URL] {
        let document = try open(pdf)
        let numbers = try selection(pages, of: document)
        let digits = String(numbers.max() ?? 1).count
        var result: [URL] = []
        for number in numbers {
            try Task.checkCancellation()
            let text = String(number)
            let padded = String(repeating: "0", count: max(0, digits - text.count)) + text
            let target = folder.appendingPathComponent(numbers.count == 1 ? "\(baseName).jpg" : "\(baseName) \(padded).jpg")
            try autoreleasepool {
                try save(try picture(of: document, number, dpi: dpi), to: target, dpi: dpi)
            }
            result.append(target)
            await Task.yield()
        }
        return result
    }

    static func stitch(_ images: [URL], to jpeg: URL) throws {
        let sizes: [(source: CGImageSource, width: Double, height: Double)] = try images.map { url in
            guard let source = CGImageSourceCreateWithURL(url as CFURL, nil),
                  let properties = CGImageSourceCopyPropertiesAtIndex(source, 0, nil) as? [CFString: Any],
                  var width = properties[kCGImagePropertyPixelWidth] as? Double,
                  var height = properties[kCGImagePropertyPixelHeight] as? Double, width > 0, height > 0
            else { throw ToolRunner.Failure(message: "One of the pictures couldn’t be read.") }
            if properties[kCGImagePropertyOrientation] as? Int ?? 1 >= 5 { swap(&width, &height) }
            return (source, width, height)
        }
        guard let common = sizes.map(\.width).max() else {
            throw ToolRunner.Failure(message: "There are no pictures to join.")
        }
        let total = sizes.reduce(0) { $0 + $1.height * common / $1.width }
        let scale = min(1, maxHeight / total, (maxStitchPixels / (common * total)).squareRoot(), maxHeight / common)
        guard scale >= 0.35 else {
            throw ToolRunner.Failure(message: "Too many pages for one image. Choose PDF instead.")
        }
        let width = Int((common * scale).rounded(.down))
        let heights = sizes.map { max(1, Int(($0.height * Double(width) / $0.width).rounded())) }
        let height = heights.reduce(0, +)
        guard let context = CGContext(data: nil, width: width, height: height, bitsPerComponent: 8, bytesPerRow: 0,
                                      space: CGColorSpace(name: CGColorSpace.displayP3)!,
                                      bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue)
        else { throw ToolRunner.Failure(message: "Not enough memory to join these pictures.") }
        context.setFillColor(CGColor(gray: 1, alpha: 1))
        context.fill(CGRect(x: 0, y: 0, width: width, height: height))
        context.interpolationQuality = .high
        var top = height
        for (item, pieceHeight) in zip(sizes, heights) {
            try autoreleasepool {
                let options: [CFString: Any] = [kCGImageSourceCreateThumbnailFromImageAlways: true,
                                                kCGImageSourceCreateThumbnailWithTransform: true,
                                                kCGImageSourceShouldCache: false,
                                                kCGImageSourceThumbnailMaxPixelSize: max(width, pieceHeight)]
                guard let piece = CGImageSourceCreateThumbnailAtIndex(item.source, 0, options as CFDictionary)
                else { throw ToolRunner.Failure(message: "One of the pictures couldn’t be read.") }
                top -= pieceHeight
                context.draw(piece, in: CGRect(x: 0, y: top, width: width, height: pieceHeight))
            }
        }
        guard let image = context.makeImage() else { throw unwritable }
        try save(image, to: jpeg, dpi: nil)
    }

    static func documentBlocks(fromPDF pdf: URL, pages: [Int]?, in folder: URL) async throws -> [DocBlock] {
        let document = try open(pdf)
        var blocks: [DocBlock] = []
        for number in try selection(pages, of: document) {
            try Task.checkCancellation()
            let image = try autoreleasepool { try picture(of: document, number, dpi: 200) }
            // The PDF's own text is exact; only a page without any has to be recognised from its picture.
            let own = ownLines(document.page(at: number - 1)!)
            let text = try await PageReader.read(image, lines: own)
            if !blocks.isEmpty { blocks.append(.pagebreak) }
            if text.characters < PageReader.substantial {
                let file = folder.appendingPathComponent(UUID().uuidString + ".jpg")
                try save(image, to: file, dpi: 200)
                let size = displayedSize(document.page(at: number - 1)!)
                blocks.append(.image(path: file.path, widthPt: size.width, heightPt: size.height, alt: "Page \(number)"))
            }
            blocks += text.blocks
        }
        return blocks
    }

    /// The lines of text stored in the page, placed as `TextRecognizer` would place them; nil if there's hardly any.
    private static func ownLines(_ page: PDFPage) -> [TextLine]? {
        guard page.numberOfCharacters >= PageReader.substantial,
              let all = page.selection(for: page.bounds(for: .cropBox)) else { return nil }
        let size = displayedSize(page)
        let shown = page.transform(for: .cropBox)          // crop box origin and page rotation
        let styled = page.attributedString                  // once per page: asking each line for its own is slow
        let lines: [TextLine] = all.selectionsByLine().compactMap { line in
            let text = (line.string ?? "").trimmingCharacters(in: .whitespacesAndNewlines)
            let box = line.bounds(for: page).applying(shown)
            guard !text.isEmpty, box.width > 0, box.height > 0 else { return nil }
            func corner(_ x: CGFloat, _ y: CGFloat) -> CGPoint { CGPoint(x: x / size.width, y: y / size.height) }
            return TextLine(text: text, topLeft: corner(box.minX, box.maxY), topRight: corner(box.maxX, box.maxY),
                            bottomRight: corner(box.maxX, box.minY), bottomLeft: corner(box.minX, box.minY), font: font(of: line, on: page, in: styled))
        }
        return lines.isEmpty ? nil : lines
    }

    /// The font most of the line is set in.
    private static func font(of line: PDFSelection, on page: PDFPage, in text: NSAttributedString?) -> TextLine.Font? {
        guard let text, line.numberOfTextRanges(on: page) > 0 else { return nil }
        let range = line.range(at: 0, on: page)
        guard range.location != NSNotFound, NSMaxRange(range) <= text.length else { return nil }
        var lengths: [NSFont: Int] = [:]
        text.enumerateAttribute(.font, in: range) { value, range, _ in
            if let font = value as? NSFont { lengths[font, default: 0] += range.length }
        }
        guard let font = lengths.max(by: { $0.value < $1.value })?.key else { return nil }
        let traits = font.fontDescriptor.symbolicTraits
        return .init(size: font.pointSize, bold: traits.contains(.bold), italic: traits.contains(.italic))
    }

    // MARK: - Text layer for scans

    private struct OverlaySpec: Encodable { var pdf: String; var overlay: String; var pages: [Int] }

    static func addMissingText(to pdf: URL, in folder: URL) async throws -> Bool {
        let candidates = picturesWithoutText(pdf)
        guard !candidates.isEmpty else { return false }
        await MainActor.run { RecognitionStatus.shared.isWanted = true }
        defer { Task { @MainActor in RecognitionStatus.shared.isWanted = false } }
        let document = try open(pdf)
        let layer = folder.appendingPathComponent(UUID().uuidString + "-text.pdf")
        let output = folder.appendingPathComponent(UUID().uuidString + ".pdf")
        defer {
            try? FileManager.default.removeItem(at: layer)
            try? FileManager.default.removeItem(at: output)
        }
        // Drawing a page is quick and one at a time (PDFKit isn't built for more); recognising is slow, so several run at once.
        var found: [Int: [TextLine]] = [:]
        try await withThrowingTaskGroup(of: (Int, [TextLine]).self) { group in
            for (position, number) in candidates.enumerated() where number <= document.pageCount {
                if position >= recognisedAtOnce, let (done, lines) = try await group.next() { found[done] = lines }
                let image = try autoreleasepool { try picture(of: document, number, dpi: 220) }
                group.addTask { (number, try await TextRecognizer.lines(in: image, orientation: .up)) }
            }
            for try await (done, lines) in group { found[done] = lines }
        }
        let pages = candidates.filter { found[$0]?.isEmpty == false }
        guard !pages.isEmpty, let context = CGContext(layer as CFURL, mediaBox: nil, nil) else { return false }
        for number in pages {
            var box = CGRect(origin: .zero, size: displayedSize(document.page(at: number - 1)!))
            context.beginPage(mediaBox: &box)
            TextRecognizer.drawInvisible(found[number] ?? [], in: context, rect: box)
            context.endPage()
        }
        context.closePDF()

        let spec = OverlaySpec(pdf: pdf.path, overlay: layer.path, pages: pages)
        do {
            try await ToolRunner.run("pdf_tools", "overlay", spec: spec, in: folder, output: output)
        } catch {
            // A file the tool can't parse: have PDFKit write it afresh and try once more.
            let rewritten = folder.appendingPathComponent(UUID().uuidString + "-rewritten.pdf")
            defer { try? FileManager.default.removeItem(at: rewritten) }
            guard document.write(to: rewritten) else { throw error }
            try await ToolRunner.run("pdf_tools", "overlay",
                                     spec: OverlaySpec(pdf: rewritten.path, overlay: layer.path, pages: pages),
                                     in: folder, output: output)
        }
        do { _ = try FileManager.default.replaceItemAt(pdf, withItemAt: output) } catch { throw unwritable }
        return true
    }

    private final class Scan {
        var hasText = false
        var hasImage = false
        var depth = 0
        var table: CGPDFOperatorTableRef?
    }

    /// Page numbers that draw a picture and show no text at all. Reads only the drawing instructions,
    /// so a long ordinary document costs a few milliseconds.
    static func picturesWithoutText(_ pdf: URL) -> [Int] {
        guard let document = CGPDFDocument(pdf as CFURL), document.isUnlocked,
              document.numberOfPages > 0, let table = CGPDFOperatorTableCreate() else { return [] }
        defer { CGPDFOperatorTableRelease(table) }

        let showText: CGPDFOperatorCallback = { _, info in
            Unmanaged<Scan>.fromOpaque(info!).takeUnretainedValue().hasText = true
        }
        for name in ["Tj", "TJ", "'", "\""] { CGPDFOperatorTableSetCallback(table, name, showText) }
        CGPDFOperatorTableSetCallback(table, "EI") { _, info in
            Unmanaged<Scan>.fromOpaque(info!).takeUnretainedValue().hasImage = true
        }
        CGPDFOperatorTableSetCallback(table, "Do") { scanner, info in
            let scan = Unmanaged<Scan>.fromOpaque(info!).takeUnretainedValue()
            var name: UnsafePointer<CChar>?
            let content = CGPDFScannerGetContentStream(scanner)
            guard CGPDFScannerPopName(scanner, &name), let name,
                  let object = CGPDFContentStreamGetResource(content, "XObject", name) else { return }
            var stream: CGPDFStreamRef?
            guard CGPDFObjectGetValue(object, .stream, &stream), let stream,
                  let dictionary = CGPDFStreamGetDictionary(stream) else { return }
            var subtype: UnsafePointer<CChar>?
            guard CGPDFDictionaryGetName(dictionary, "Subtype", &subtype), let subtype else { return }
            if strcmp(subtype, "Image") == 0 {
                scan.hasImage = true
            } else if strcmp(subtype, "Form") == 0, !scan.hasText, scan.depth < 8 {
                var resources: CGPDFDictionaryRef?
                CGPDFDictionaryGetDictionary(dictionary, "Resources", &resources)
                let form = CGPDFContentStreamCreateWithStream(stream, resources ?? dictionary, content)
                let inner = CGPDFScannerCreate(form, scan.table, info)
                scan.depth += 1
                CGPDFScannerScan(inner)
                scan.depth -= 1
                CGPDFScannerRelease(inner)
                CGPDFContentStreamRelease(form)
            }
        }

        var result: [Int] = []
        for number in 1...document.numberOfPages {
            guard let page = document.page(at: number) else { continue }
            let scan = Scan()
            scan.table = table
            let content = CGPDFContentStreamCreateWithPage(page)
            let scanner = CGPDFScannerCreate(content, table, Unmanaged.passUnretained(scan).toOpaque())
            withExtendedLifetime(scan) { _ = CGPDFScannerScan(scanner) }
            CGPDFScannerRelease(scanner)
            CGPDFContentStreamRelease(content)
            if scan.hasImage, !scan.hasText { result.append(number) }
        }
        return result
    }

    // MARK: - Pages

    private static func open(_ pdf: URL) throws -> PDFDocument {
        guard let document = PDFDocument(url: pdf), document.pageCount > 0 else { throw unreadable }
        guard !document.isLocked else { throw ToolRunner.Failure(message: "This PDF is password-protected.") }
        return document
    }

    private static func selection(_ pages: [Int]?, of document: PDFDocument) throws -> [Int] {
        let numbers = pages?.filter { $0 >= 1 && $0 <= document.pageCount } ?? Array(1...document.pageCount)
        guard !numbers.isEmpty else { throw ToolRunner.Failure(message: "Those pages aren’t in this document.") }
        return numbers
    }

    private static func displayedSize(_ page: PDFPage) -> CGSize {
        let box = page.bounds(for: .cropBox)
        return page.rotation % 180 == 0 ? box.size : CGSize(width: box.height, height: box.width)
    }

    /// The page as it is shown (crop box, rotation and annotations applied) on white.
    private static func picture(of document: PDFDocument, _ number: Int, dpi: CGFloat) throws -> CGImage {
        guard let page = document.page(at: number - 1) else { throw unreadable }
        let size = displayedSize(page)
        guard size.width > 0, size.height > 0 else { throw unreadable }
        let scale = min(dpi / 72, (maxPagePixels / (size.width * size.height)).squareRoot(),
                        maxHeight / max(size.width, size.height))
        let width = max(1, Int((size.width * scale).rounded()))
        let height = max(1, Int((size.height * scale).rounded()))
        guard let context = CGContext(data: nil, width: width, height: height, bitsPerComponent: 8, bytesPerRow: 0,
                                      space: CGColorSpace(name: CGColorSpace.sRGB)!,
                                      bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue)
        else { throw ToolRunner.Failure(message: "Not enough memory to draw this page.") }
        context.setFillColor(CGColor(gray: 1, alpha: 1))
        context.fill(CGRect(x: 0, y: 0, width: width, height: height))
        context.scaleBy(x: CGFloat(width) / size.width, y: CGFloat(height) / size.height)
        page.draw(with: .cropBox, to: context)
        guard let image = context.makeImage() else { throw unreadable }
        return image
    }

    private static func save(_ image: CGImage, to url: URL, dpi: CGFloat?) throws {
        guard let destination = CGImageDestinationCreateWithURL(url as CFURL, UTType.jpeg.identifier as CFString, 1, nil)
        else { throw unwritable }
        var options: [CFString: Any] = [kCGImageDestinationLossyCompressionQuality: 0.92]
        if let dpi {
            options[kCGImagePropertyDPIWidth] = dpi
            options[kCGImagePropertyDPIHeight] = dpi
        }
        CGImageDestinationAddImage(destination, image, options as CFDictionary)
        guard CGImageDestinationFinalize(destination) else { throw unwritable }
    }
}
