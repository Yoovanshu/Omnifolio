import ImageIO
import UniformTypeIdentifiers
import Vision

struct TextRun: Encodable, Sendable {
    var text: String
    var bold = false
    var italic = false
    var underline = false
    var link: String?
}

/// One block of the docx spec that `ooxml_build.py build-docx` reads.
enum DocBlock: Encodable, Sendable {
    case heading(level: Int, runs: [TextRun])
    case paragraph(align: String, runs: [TextRun])
    case bullet(level: Int, ordered: Bool, runs: [TextRun])
    case table(header: Bool, rows: [[[TextRun]]])
    case image(path: String, widthPt: Double, heightPt: Double, alt: String)
    case pagebreak

    private enum Key: String, CodingKey {
        case type, level, runs, align, ordered, header, rows, path, alt
        case widthPt = "width_pt", heightPt = "height_pt"
    }

    func encode(to encoder: Encoder) throws {
        var box = encoder.container(keyedBy: Key.self)
        switch self {
        case let .heading(level, runs):
            try box.encode("heading", forKey: .type)
            try box.encode(level, forKey: .level)
            try box.encode(runs, forKey: .runs)
        case let .paragraph(align, runs):
            try box.encode("paragraph", forKey: .type)
            try box.encode(align, forKey: .align)
            try box.encode(runs, forKey: .runs)
        case let .bullet(level, ordered, runs):
            try box.encode("bullet", forKey: .type)
            try box.encode(level, forKey: .level)
            try box.encode(ordered, forKey: .ordered)
            try box.encode(runs, forKey: .runs)
        case let .table(header, rows):
            try box.encode("table", forKey: .type)
            try box.encode(header, forKey: .header)
            try box.encode(rows, forKey: .rows)
        case let .image(path, width, height, alt):
            try box.encode("image", forKey: .type)
            try box.encode(path, forKey: .path)
            try box.encode(width, forKey: .widthPt)
            try box.encode(height, forKey: .heightPt)
            try box.encode(alt, forKey: .alt)
        case .pagebreak:
            try box.encode("pagebreak", forKey: .type)
        }
    }
}

struct SlideImage: Encodable, Sendable {
    var image: String
    var alt: String
    var width_pt: Double
    var height_pt: Double
}

/// Photos in, documents out. Nothing that says where or when a photo was taken is carried over.
enum PhotoTools {
    private static let longSide = 842.0                  // A4's long side, in points
    private static let readingPixels = 16_000_000.0      // recognition gains nothing beyond this
    private static let hugeLossless = 6_000_000

    private static var unreadable: ToolRunner.Failure { .init(message: "This picture couldn’t be read.") }
    private static var unwritable: ToolRunner.Failure { .init(message: "Couldn’t save the picture. Check the disk space.") }

    static func isPhoto(_ url: URL) -> Bool {
        let type = (try? url.resourceValues(forKeys: [.contentTypeKey]))?.contentType
            ?? UTType(filenameExtension: url.pathExtension)
        guard let type, type.conforms(to: .image) else { return false }
        let excluded = ["public.svg-image", "com.adobe.pdf", "com.apple.icns", "com.microsoft.ico", "com.microsoft.cur"]
        guard !excluded.contains(type.identifier) else { return false }
        let readable = CGImageSourceCopyTypeIdentifiers() as? [String] ?? []
        return readable.contains(type.identifier)
            || readable.contains { UTType($0).map { type.conforms(to: $0) && $0 != .image } ?? false }
    }

    // MARK: - Outputs

    static func makePDF(from photo: URL, title: String, to pdf: URL) async throws {
        let source = try open(photo)
        let info = [kCGPDFContextTitle: title, kCGPDFContextCreator: "Word to PDF"] as CFDictionary
        guard let context = CGContext(pdf as CFURL, mediaBox: nil, info) else { throw unwritable }
        for index in frames(of: source) {
            try Task.checkCancellation()
            let frame = try frameInfo(source, index)
            let lines = try await TextRecognizer.lines(in: try upright(source, frame, maxPixels: readingPixels),
                                                       orientation: .up)
            try autoreleasepool {
                let image = try pageImage(source, frame)
                let size = frame.uprightPoints(longSide: longSide)
                var box = CGRect(origin: .zero, size: size)
                context.beginPage(mediaBox: &box)
                context.saveGState()
                context.concatenate(orientationTransform(frame.orientation, width: size.width, height: size.height))
                let turned = frame.orientation >= 5
                context.interpolationQuality = .high
                context.draw(image, in: CGRect(x: 0, y: 0, width: turned ? size.height : size.width,
                                               height: turned ? size.width : size.height))
                context.restoreGState()
                TextRecognizer.drawInvisible(lines, in: context, rect: box)
                context.endPage()
            }
        }
        context.closePDF()
        guard FileManager.default.fileExists(atPath: pdf.path) else { throw unwritable }
    }

    static func makeJPEGs(from photo: URL, in folder: URL, baseName: String) throws -> [URL] {
        let source = try open(photo)
        let indexes = frames(of: source)
        let digits = String(indexes.count).count
        return try indexes.enumerated().map { position, index in
            try autoreleasepool {
                let number = String(position + 1)
                let name = indexes.count == 1 ? baseName
                    : "\(baseName) \(String(repeating: "0", count: digits - number.count))\(number)"
                let target = folder.appendingPathComponent(name + ".jpg")
                let frame = try frameInfo(source, index)
                let data: Data
                if let original = untouchedJPEG(source, frame), frame.orientation == 1 {
                    data = original
                } else {
                    data = try jpeg(try upright(source, frame), quality: 0.95)
                }
                do { try data.write(to: target) } catch { throw unwritable }
                return target
            }
        }
    }

    static func slideImages(from photo: URL, in folder: URL) throws -> [SlideImage] {
        let source = try open(photo)
        let alt = photo.deletingPathExtension().lastPathComponent
        return try frames(of: source).map { index in
            try autoreleasepool {
                let frame = try frameInfo(source, index)
                let file = try officeImage(source, frame, in: folder)
                let size = frame.uprightPoints(longSide: longSide)
                return SlideImage(image: file.path, alt: alt, width_pt: size.width, height_pt: size.height)
            }
        }
    }

    static func documentBlocks(from photo: URL, in folder: URL) async throws -> [DocBlock] {
        let source = try open(photo)
        var blocks: [DocBlock] = []
        for index in frames(of: source) {
            try Task.checkCancellation()
            let frame = try frameInfo(source, index)
            let text = try await PageReader.read(try upright(source, frame, maxPixels: readingPixels))
            if !blocks.isEmpty { blocks.append(.pagebreak) }
            if text.characters >= PageReader.substantial {
                blocks += text.blocks
            } else {
                let file = try autoreleasepool { try officeImage(source, frame, in: folder) }
                let size = frame.uprightPoints(longSide: longSide)
                blocks.append(.image(path: file.path, widthPt: size.width, heightPt: size.height,
                                     alt: photo.deletingPathExtension().lastPathComponent))
                blocks += text.blocks
            }
        }
        return blocks
    }

    // MARK: - Reading

    private struct Frame {
        let index: Int
        let width, height: Int          // as stored, before orientation
        let orientation: Int
        let type: UTType
        let hasAlpha: Bool
        let depth: Int
        let fileSize: Int

        var uprightSize: (width: Int, height: Int) { orientation >= 5 ? (height, width) : (width, height) }

        func uprightPoints(longSide: Double) -> CGSize {
            let (w, h) = uprightSize
            let scale = longSide / Double(max(w, h))
            return CGSize(width: Double(w) * scale, height: Double(h) * scale)
        }
    }

    private static func open(_ url: URL) throws -> (source: CGImageSource, url: URL) {
        guard let source = CGImageSourceCreateWithURL(url as CFURL, [kCGImageSourceShouldCache: false] as CFDictionary),
              CGImageSourceGetCount(source) > 0 else { throw unreadable }
        return (source, url)
    }

    /// Every page of a TIFF; for anything else the main picture (a GIF's first frame).
    private static func frames(of file: (source: CGImageSource, url: URL)) -> [Int] {
        let type = CGImageSourceGetType(file.source) as String?
        if type == UTType.tiff.identifier { return Array(0..<CGImageSourceGetCount(file.source)) }
        if type == UTType.gif.identifier { return [0] }
        return [CGImageSourceGetPrimaryImageIndex(file.source)]
    }

    private static func frameInfo(_ file: (source: CGImageSource, url: URL), _ index: Int) throws -> Frame {
        guard let properties = CGImageSourceCopyPropertiesAtIndex(file.source, index, nil) as? [CFString: Any],
              let width = properties[kCGImagePropertyPixelWidth] as? Int,
              let height = properties[kCGImagePropertyPixelHeight] as? Int, width > 0, height > 0,
              let identifier = CGImageSourceGetType(file.source) as String?, let type = UTType(identifier)
        else { throw unreadable }
        let orientation = properties[kCGImagePropertyOrientation] as? Int ?? 1
        return Frame(index: index, width: width, height: height,
                     orientation: (1...8).contains(orientation) ? orientation : 1, type: type,
                     hasAlpha: properties[kCGImagePropertyHasAlpha] as? Bool ?? false,
                     depth: properties[kCGImagePropertyDepth] as? Int ?? 8,
                     fileSize: (try? file.url.resourceValues(forKeys: [.fileSizeKey]))?.fileSize ?? 0)
    }

    private static func decode(_ file: (source: CGImageSource, url: URL), _ frame: Frame) throws -> CGImage {
        guard let image = CGImageSourceCreateImageAtIndex(file.source, frame.index, nil) else { throw unreadable }
        return image
    }

    /// The picture turned the right way up, optionally reduced to at most `maxPixels`.
    private static func upright(_ file: (source: CGImageSource, url: URL), _ frame: Frame,
                                maxPixels: Double = .infinity) throws -> CGImage {
        let pixels = Double(frame.width) * Double(frame.height)
        if frame.orientation == 1, pixels <= maxPixels, !frame.hasAlpha, frame.depth <= 8 {
            return try decode(file, frame)
        }
        let longest = Double(max(frame.width, frame.height)) * min(1, (maxPixels / pixels).squareRoot())
        let options: [CFString: Any] = [kCGImageSourceCreateThumbnailFromImageAlways: true,
                                        kCGImageSourceCreateThumbnailWithTransform: true,
                                        kCGImageSourceThumbnailMaxPixelSize: Int(longest)]
        guard let turned = CGImageSourceCreateThumbnailAtIndex(file.source, frame.index, options as CFDictionary)
        else { throw unreadable }
        return try flattened(turned)
    }

    /// 8-bit and opaque (transparency onto white), keeping a wide-gamut colour space where there is one.
    private static func flattened(_ image: CGImage) throws -> CGImage {
        let opaque = [CGImageAlphaInfo.none, .noneSkipFirst, .noneSkipLast].contains(image.alphaInfo)
        let space = image.colorSpace
        let model = space?.model
        let hdr = space.map { CGColorSpaceUsesITUR_2100TF($0) } ?? false
        if opaque, image.bitsPerComponent <= 8, !hdr, model == .rgb || model == .monochrome { return image }

        let gray = model == .monochrome && !hdr
        let target: CGColorSpace
        if let space, !hdr, space.supportsOutput, model == .rgb || model == .monochrome {
            target = space
        } else {
            target = CGColorSpace(name: hdr ? CGColorSpace.displayP3 : CGColorSpace.sRGB)!
        }
        guard let context = CGContext(data: nil, width: image.width, height: image.height, bitsPerComponent: 8,
                                      bytesPerRow: 0, space: target,
                                      bitmapInfo: (gray ? CGImageAlphaInfo.none : .noneSkipLast).rawValue)
        else { throw unreadable }
        let all = CGRect(x: 0, y: 0, width: image.width, height: image.height)
        context.setFillColor(CGColor(gray: 1, alpha: 1))
        context.fill(all)
        context.draw(image, in: all)
        guard let result = context.makeImage() else { throw unreadable }
        return result
    }

    // MARK: - Writing

    /// PNG, BMP, GIF and TIFF are kept exactly; only a huge photographic one is worth compressing.
    private static func keepsPixels(_ frame: Frame) -> Bool {
        let lossless: [UTType] = [.png, .bmp, .gif, .tiff]
        guard lossless.contains(where: { frame.type.conforms(to: $0) }) else { return false }
        return !([.png, .tiff].contains(frame.type) && frame.fileSize > hugeLossless)
    }

    private static func fallbackQuality(_ frame: Frame) -> Double {
        [.png, .tiff, .bmp].contains(frame.type) ? 0.95 : 0.92
    }

    /// The image to draw on a PDF page, stored the way that keeps quality without bloating the file.
    private static func pageImage(_ file: (source: CGImageSource, url: URL), _ frame: Frame) throws -> CGImage {
        if let original = untouchedJPEG(file, frame), let image = jpegImage(original) { return image }
        let image = try flattened(try decode(file, frame))
        if keepsPixels(frame) { return image }
        // Quartz stores a JPEG-backed image as is, so this is what sets the size of the PDF.
        guard let compressed = jpegImage(try jpeg(image, quality: fallbackQuality(frame))) else { throw unreadable }
        return compressed
    }

    /// A JPEG or PNG for Word and PowerPoint: upright and without metadata.
    private static func officeImage(_ file: (source: CGImageSource, url: URL), _ frame: Frame, in folder: URL) throws -> URL {
        let data: Data
        var suffix = "jpg"
        if frame.orientation == 1, let original = untouchedJPEG(file, frame) {
            data = original
        } else if keepsPixels(frame) {
            data = try encode(try upright(file, frame), as: .png, quality: nil)
            suffix = "png"
        } else {
            data = try jpeg(try upright(file, frame), quality: fallbackQuality(frame))
        }
        let target = folder.appendingPathComponent(UUID().uuidString + "." + suffix)
        do { try data.write(to: target) } catch { throw unwritable }
        return target
    }

    private static func encode(_ image: CGImage, as type: UTType, quality: Double?) throws -> Data {
        let data = NSMutableData()
        guard let destination = CGImageDestinationCreateWithData(data, type.identifier as CFString, 1, nil)
        else { throw unwritable }
        let options = quality.map { [kCGImageDestinationLossyCompressionQuality: $0] as CFDictionary }
        CGImageDestinationAddImage(destination, image, options)
        guard CGImageDestinationFinalize(destination) else { throw unwritable }
        return data as Data
    }

    private static func jpeg(_ image: CGImage, quality: Double) throws -> Data {
        let data = try encode(image, as: .jpeg, quality: quality)
        return stripped(data) ?? data
    }

    private static func jpegImage(_ data: Data) -> CGImage? {
        CGDataProvider(data: data as CFData).flatMap {
            CGImage(jpegDataProviderSource: $0, decode: nil, shouldInterpolate: true, intent: .defaultIntent)
        }
    }

    /// The source's own compressed data minus its metadata, if it is an ordinary JPEG.
    private static func untouchedJPEG(_ file: (source: CGImageSource, url: URL), _ frame: Frame) -> Data? {
        guard frame.type == .jpeg, let data = try? Data(contentsOf: file.url, options: .mappedIfSafe),
              let clean = stripped(data) else { return nil }
        // CMYK JPEGs are inverted by convention, which passing through would get wrong.
        guard let image = jpegImage(clean), image.colorSpace?.model != .cmyk else { return nil }
        return clean
    }

    /// Copies a JPEG without EXIF (and its GPS position), XMP, comments, thumbnails or the extra
    /// pictures appended after the end; the compressed image itself is not touched.
    static func stripped(_ data: Data) -> Data? {
        data.withUnsafeBytes { (raw: UnsafeRawBufferPointer) -> Data? in
            let bytes = raw.bindMemory(to: UInt8.self)
            let count = bytes.count
            guard count > 4, bytes[0] == 0xFF, bytes[1] == 0xD8 else { return nil }
            var out = Data(capacity: count)
            out.append(contentsOf: [0xFF, 0xD8])
            var i = 2
            while i + 1 < count {
                guard bytes[i] == 0xFF else { return nil }
                let marker = bytes[i + 1]
                if marker == 0xFF { i += 1; continue }
                if marker == 0xD9 { break }
                if marker == 0x01 || (0xD0...0xD7).contains(marker) { out.append(contentsOf: [0xFF, marker]); i += 2; continue }
                guard i + 3 < count else { break }
                let length = Int(bytes[i + 2]) << 8 | Int(bytes[i + 3])
                let end = i + 2 + length
                guard length >= 2, end <= count else { return nil }

                func starts(_ tag: String) -> Bool {
                    let t = Array(tag.utf8)
                    return length - 2 >= t.count && t.indices.allSatisfy { bytes[i + 4 + $0] == t[$0] }
                }
                switch marker {
                case 0xE0 where starts("JFIF\0") && length >= 16:
                    out.append(contentsOf: [0xFF, 0xE0, 0x00, 0x10])
                    out.append(contentsOf: bytes[(i + 4)..<(i + 16)])
                    out.append(contentsOf: [0, 0])                       // no thumbnail
                case 0xE2 where starts("ICC_PROFILE\0"), 0xEE where starts("Adobe"):
                    out.append(contentsOf: bytes[i..<end])
                case 0xE0...0xEF, 0xFE:
                    break
                default:
                    out.append(contentsOf: bytes[i..<end])
                }
                i = end
                guard marker == 0xDA else { continue }
                // Entropy-coded data runs until the next marker that isn't stuffing or a restart.
                var j = i
                while j + 1 < count {
                    if bytes[j] == 0xFF, bytes[j + 1] != 0x00, !(0xD0...0xD7).contains(bytes[j + 1]) { break }
                    j += 1
                }
                if j + 1 >= count { j = count }
                out.append(contentsOf: bytes[i..<j])
                i = j
            }
            out.append(contentsOf: [0xFF, 0xD9])
            return out
        }
    }

    /// Maps the picture as stored (in a box of its own width and height) to the upright page.
    private static func orientationTransform(_ orientation: Int, width w: Double, height h: Double) -> CGAffineTransform {
        switch orientation {
        case 2: CGAffineTransform(a: -1, b: 0, c: 0, d: 1, tx: w, ty: 0)
        case 3: CGAffineTransform(a: -1, b: 0, c: 0, d: -1, tx: w, ty: h)
        case 4: CGAffineTransform(a: 1, b: 0, c: 0, d: -1, tx: 0, ty: h)
        case 5: CGAffineTransform(a: 0, b: -1, c: -1, d: 0, tx: w, ty: h)
        case 6: CGAffineTransform(a: 0, b: -1, c: 1, d: 0, tx: 0, ty: h)
        case 7: CGAffineTransform(a: 0, b: 1, c: 1, d: 0, tx: 0, ty: 0)
        case 8: CGAffineTransform(a: 0, b: 1, c: -1, d: 0, tx: w, ty: 0)
        default: .identity
        }
    }
}

// MARK: - Reading a page of text

/// Turns a picture of a page into headings, paragraphs, lists and tables in reading order.
enum PageReader {
    static let substantial = 40

    struct Page: Sendable {
        var blocks: [DocBlock]
        var characters: Int
    }

    /// `lines`: the page's text and its place, if already known; otherwise it is recognised.
    static func read(_ image: CGImage, lines known: [TextLine]? = nil) async throws -> Page {
        // The text always comes from the line recogniser: the document recogniser of macOS 26 finds
        // tables and lists, but misreads and drops lines of dense text.
        let lines = if let known { known } else { try await TextRecognizer.lines(in: image, orientation: .up) }
        var blocks: [DocBlock]?
        if #available(macOS 26.0, *), !lines.isEmpty { blocks = try? await structured(image, lines) }
        let result = blocks ?? group(lines)
        return Page(blocks: result, characters: characters(in: result))
    }

    /// Arranges the recognised lines by the tables, lists and paragraphs found on the page.
    @available(macOS 26.0, *)
    private static func structured(_ image: CGImage, _ lines: [TextLine]) async throws -> [DocBlock]? {
        var request = RecognizeDocumentsRequest()
        // Only its layout is used, so detecting the language matters only for scripts written without spaces.
        request.textRecognitionOptions.automaticallyDetectLanguage = lines.contains {
            $0.text.unicodeScalars.contains { (0x0E00...0x0EFF).contains($0.value) || (0x3040...0xD7AF).contains($0.value) }
        }
        guard let document = try await request.perform(on: image).first?.document else { return nil }

        var free = lines
        /// Removes and returns the lines whose middle lies in `box`.
        func take(_ box: CGRect, maxWidth: Double = .infinity) -> [TextLine] {
            let area = box.insetBy(dx: -0.005, dy: -0.003)
            func inside(_ line: TextLine) -> Bool {
                area.contains(middle(line)) && line.bottomRight.x - line.bottomLeft.x <= maxWidth
            }
            let taken = free.filter(inside)
            free.removeAll(where: inside)
            return taken
        }

        // Boxes are normalised with the origin bottom-left.
        var special: [(box: CGRect, blocks: [DocBlock])] = []
        for table in document.tables {
            let cells = table.rows.flatMap { $0 }
            let columns = cells.map { $0.columnRange.upperBound + 1 }.max() ?? 0
            let count = cells.map { $0.rowRange.upperBound + 1 }.max() ?? 0
            guard columns > 0, count > 0 else { continue }
            var rows = Array(repeating: Array(repeating: [TextRun(text: "")], count: columns), count: count)
            var seen = Set<[Int]>()
            for cell in cells {      // a merged cell is listed in each row it spans
                let at = [cell.rowRange.lowerBound, cell.columnRange.lowerBound]
                guard seen.insert(at).inserted else { continue }
                let box = cell.content.boundingRegion.boundingBox.cgRect
                let found = take(box, maxWidth: box.width * 1.25)
                let text = found.isEmpty ? cell.content.text.transcript.replacingOccurrences(of: "\n", with: " ")
                    : reflow(found.map(\.text))
                rows[at[0]][at[1]] = [TextRun(text: text)]
            }
            let box = table.boundingRegion.boundingBox.cgRect
            _ = take(box)      // a line running across cells is already in them
            special.append((box, [.table(header: count > 1, rows: rows)]))
        }
        for list in document.lists {
            var items: [DocBlock] = []
            guard list.items.count > 1 else { continue }      // a numbered heading, more likely: read as a paragraph below
            for item in list.items {
                let found = take(item.content.boundingRegion.boundingBox.cgRect)
                guard !found.isEmpty else { continue }
                let ordered = item.markerString.first.map { $0.isNumber || $0.isLetter } ?? false
                items.append(.bullet(level: 0, ordered: ordered,
                                     runs: [styled(unmarked(reflow(found.map(\.text))).text, found)]))
            }
            if !items.isEmpty { special.append((list.boundingRegion.boundingBox.cgRect, items)) }
        }

        let body = bodySize(lines)
        let title = document.title?.transcript
        let typical = typicalHeight(lines)
        var paragraphs: [(box: CGRect, blocks: [DocBlock])] = []
        for paragraph in document.paragraphs {
            let box = paragraph.boundingRegion.boundingBox.cgRect
            let found = take(box)
            guard !found.isEmpty else { continue }
            let text = reflow(found.map(\.text))
            let item = unmarked(text)
            // The "title" is only believed if it is also set larger than the body text.
            let block: DocBlock = if let heading = heading(found, body: body) {
                heading
            } else if paragraph.transcript == title, text.count < 120, height(found[0]) > 1.25 * typical {
                .heading(level: 1, runs: [TextRun(text: text)])
            } else if item.ordered == false {
                .bullet(level: 0, ordered: false, runs: [styled(item.text, found)])
            } else {
                .paragraph(align: "left", runs: [styled(text, found)])     // a lone "2." keeps its own number
            }
            paragraphs.append((box, [block]))
        }
        // Whatever the document recogniser left out keeps its place on the page.
        special += free.map { line in
            let box = CGRect(x: line.bottomLeft.x, y: line.bottomLeft.y,
                             width: line.bottomRight.x - line.bottomLeft.x, height: line.topLeft.y - line.bottomLeft.y)
            return (box, heading([line], body: body).map { [$0] } ?? group([line]))
        }
        special.sort { $0.box.maxY > $1.box.maxY }

        var blocks: [DocBlock] = []
        var next = 0
        for paragraph in paragraphs {
            while next < special.count, special[next].box.maxY > paragraph.box.maxY,
                  special[next].box.minX < paragraph.box.maxX, paragraph.box.minX < special[next].box.maxX {
                blocks += special[next].blocks
                next += 1
            }
            blocks += paragraph.blocks
        }
        return blocks + special[next...].flatMap(\.blocks)
    }

    /// The size most of the page's text is set in; nil when only a picture is known.
    private static func bodySize(_ lines: [TextLine]) -> Double? {
        var characters: [Double: Int] = [:]
        for line in lines { if let font = line.font { characters[font.size.rounded(), default: 0] += line.text.count } }
        return characters.max { $0.value < $1.value }?.key
    }

    /// A heading, judged by the PDF's own font: clearly larger than the body text, or short and all bold.
    private static func heading(_ lines: [TextLine], body: Double?) -> DocBlock? {
        guard let body, body > 0, let font = lines.first?.font, lines.allSatisfy({ $0.font == font }) else { return nil }
        let text = reflow(lines.map(\.text))
        let ratio = font.size / body
        guard text.count < 150, unmarked(text).ordered != false, ratio >= 1.15 || (font.bold && ratio >= 0.95 && text.count < 80) else { return nil }
        return .heading(level: ratio >= 1.6 ? 1 : ratio >= 1.25 ? 2 : 3, runs: [TextRun(text: text)])
    }

    private static func styled(_ text: String, _ lines: [TextLine]) -> TextRun {
        TextRun(text: text, bold: lines.allSatisfy { $0.font?.bold == true }, italic: lines.allSatisfy { $0.font?.italic == true })
    }

    private static func middle(_ line: TextLine) -> CGPoint {
        CGPoint(x: (line.bottomLeft.x + line.topRight.x) / 2, y: (line.bottomLeft.y + line.topRight.y) / 2)
    }

    private static func characters(in blocks: [DocBlock]) -> Int {
        func count(_ runs: [TextRun]) -> Int { runs.reduce(0) { $0 + $1.text.count } }
        return blocks.reduce(0) { total, block in
            switch block {
            case let .heading(_, runs), let .paragraph(_, runs), let .bullet(_, _, runs): total + count(runs)
            case let .table(_, rows): total + rows.flatMap { $0 }.reduce(0) { $0 + count($1) }
            default: total
            }
        }
    }

    /// Wrapped lines back into running text: no space inside Chinese or Japanese, hyphenated words rejoined.
    private static func reflow(_ lines: [String]) -> String {
        lines.reduce(into: "") { result, line in
            guard let last = result.last else { result = line; return }
            let cjk = last.unicodeScalars.first.map { (0x3000...0x9FFF).contains($0.value) } ?? false
            if last == "-", result.dropLast().last?.isLetter == true, line.first?.isLowercase == true {
                result.removeLast()
                result += line
            } else {
                result += cjk ? line : " " + line
            }
        }
    }

    /// Splits a leading bullet or number off a line; `ordered` is nil if there is none.
    /// (U+F0xx: bullets from the Symbol and Wingdings fonts, which Word uses.)
    private static func unmarked(_ text: String) -> (text: String, ordered: Bool?) {
        if let match = text.prefixMatch(of: /\s*(?:[\u{F000}-\u{F0FF}]\s*|[•◦▪‣●○·*–-]\s+)/) { return (String(text[match.range.upperBound...]), false) }
        if let match = text.prefixMatch(of: /\s*(\d{1,2}|[a-z])[.)]\s+/) { return (String(text[match.range.upperBound...]), true) }
        return (text, nil)
    }

    private static func height(_ line: TextLine) -> Double { line.topLeft.y - line.bottomLeft.y }

    /// The median line height: the body text's size.
    private static func typicalHeight(_ lines: [TextLine]) -> Double {
        lines.map(height).sorted().dropFirst(lines.count / 2).first ?? 0
    }

    /// Without the document recogniser (before macOS 26), lines that sit close together form a paragraph.
    static func group(_ lines: [TextLine]) -> [DocBlock] {
        let typical = typicalHeight(lines)
        var groups: [[TextLine]] = []
        for line in lines {
            if let previous = groups.last?.last,
               previous.bottomLeft.y - line.topLeft.y < 0.7 * height(line),
               line.topLeft.y < previous.topLeft.y,
               line.bottomLeft.x < previous.bottomRight.x, previous.bottomLeft.x < line.bottomRight.x,
               abs(height(line) - height(previous)) < 0.35 * height(previous),
               unmarked(line.text).ordered == nil {
                groups[groups.count - 1].append(line)
            } else {
                groups.append([line])
            }
        }
        return groups.map { group in
            let text = reflow(group.map(\.text))
            let item = unmarked(text)
            if let ordered = item.ordered { return .bullet(level: 0, ordered: ordered, runs: [TextRun(text: item.text)]) }
            if group.count <= 2, text.count < 90, height(group[0]) > 1.4 * typical {
                return .heading(level: 1, runs: [TextRun(text: text)])
            }
            return .paragraph(align: "left", runs: [TextRun(text: text)])
        }
    }
}
