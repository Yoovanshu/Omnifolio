import Combine
import CoreText
import Vision

/// One recognised line. Corners are normalised 0...1, origin bottom-left, relative to the upright image.
struct TextLine: Sendable {
    let text: String
    let topLeft, topRight, bottomRight, bottomLeft: CGPoint
    /// Known only when the line comes from a PDF's own text instead of from a picture.
    var font: Font?

    struct Font: Sendable, Equatable {
        let size: Double
        let bold, italic: Bool
    }
}

/// Offline text recognition (Apple's Vision), and writing its result invisibly over a page.
enum TextRecognizer {
    /// Reads in the languages of this Mac first. Detecting the language can pull in further models, each with its own
    /// slow one-time setup, just because a page has a few symbols; so that's only for pages that come out badly.
    static func lines(in image: CGImage, orientation: CGImagePropertyOrientation) async throws -> [TextLine] {
        try await offload {
            let usual = try recognise(image, orientation, detectingLanguage: false)
            guard usual.confidence < 0.6 else { return usual.lines }
            let detected = try recognise(image, orientation, detectingLanguage: true)
            return detected.confidence > usual.confidence ? detected.lines : usual.lines
        }
    }

    /// `confidence` is the average over the lines (clear text is close to 1), and 0 if nothing was found.
    private static func recognise(_ image: CGImage, _ orientation: CGImagePropertyOrientation,
                                  detectingLanguage: Bool) throws -> (lines: [TextLine], confidence: Double) {
        let request = VNRecognizeTextRequest()
        request.recognitionLevel = .accurate
        request.usesLanguageCorrection = true
        request.automaticallyDetectsLanguage = detectingLanguage
        if !detectingLanguage { request.recognitionLanguages = usualLanguages }
        do {
            try VNImageRequestHandler(cgImage: image, orientation: orientation).perform([request])
        } catch {
            throw ToolRunner.Failure(message: "Couldn’t read the text in this picture.")
        }
        var total = 0.0
        let lines: [TextLine] = (request.results ?? []).compactMap { observation in
            guard let best = observation.topCandidates(1).first else { return nil }
            total += Double(best.confidence)
            return TextLine(text: best.string, topLeft: observation.topLeft, topRight: observation.topRight,
                            bottomRight: observation.bottomRight, bottomLeft: observation.bottomLeft)
        }
        return (lines, lines.isEmpty ? 0 : total / Double(lines.count))
    }

    /// The Mac's own languages that can be recognised, and English.
    private static let usualLanguages: [String] = {
        let supported = (try? VNRecognizeTextRequest().supportedRecognitionLanguages()) ?? []
        var result: [String] = []
        for wanted in Locale.preferredLanguages.map(Locale.Language.init(identifier:)) + [.init(identifier: "en-US")] {
            let match = supported.first {
                let language = Locale.Language(identifier: $0)
                return language.languageCode == wanted.languageCode && language.script == wanted.script
            }
            if let match, !result.contains(match) { result.append(match) }
        }
        return result.isEmpty ? ["en-US"] : result
    }()

    /// The first recognition after installing sets up its models (up to a minute or so); doing it early hides that.
    /// It has to be a page full of text: a small picture sets up only the part that looks for text, not the one that reads it.
    static func warmUp() async {
        let width = 1700, height = 2200, size = 34.0
        guard let context = CGContext(data: nil, width: width, height: height, bitsPerComponent: 8, bytesPerRow: 0,
                                      space: CGColorSpaceCreateDeviceRGB(),
                                      bitmapInfo: CGImageAlphaInfo.noneSkipLast.rawValue) else { return }
        context.setFillColor(CGColor(gray: 1, alpha: 1))
        context.fill(CGRect(x: 0, y: 0, width: width, height: height))
        let font = CTFontCreateWithName("Helvetica" as CFString, size, nil)
        let samples = ["The quick brown fox jumps over the lazy dog, 1234567890.", "A short line",
                       "A longer line of ordinary words that fills most of the width of the page.", "Total: 45.20 (12%)"]
        for (row, y) in stride(from: Double(height) - 2 * size, to: size, by: -1.6 * size).enumerated() {
            let text = NSAttributedString(string: samples[row % samples.count],
                                          attributes: [.init(kCTFontAttributeName as String): font])
            context.textPosition = CGPoint(x: 2 * size, y: y)
            CTLineDraw(CTLineCreateWithAttributedString(text), context)
        }
        guard let image = context.makeImage() else { return }
        _ = try? await PageReader.read(image)      // both recognisers: text, and page layout
        await MainActor.run { RecognitionStatus.shared.isReady = true }
    }

    /// Text that can be selected, searched and copied but not seen: each line is stretched to its
    /// box in the picture (and rotated with it), so selections sit on the words.
    static func drawInvisible(_ lines: [TextLine], in context: CGContext, rect: CGRect) {
        let font = CTFontCreateWithName("Helvetica" as CFString, 100, nil)
        let ascent = CTFontGetAscent(font), descent = CTFontGetDescent(font)
        context.saveGState()
        defer { context.restoreGState() }
        context.setTextDrawingMode(.invisible)
        context.textMatrix = .identity

        func place(_ point: CGPoint) -> CGPoint {
            CGPoint(x: rect.minX + point.x * rect.width, y: rect.minY + point.y * rect.height)
        }
        for line in lines {
            // Colour emoji are bitmaps and would show despite the invisible mode.
            let string = String(String.UnicodeScalarView(line.text.unicodeScalars.filter { !$0.properties.isEmojiPresentation }))
            guard !string.isEmpty else { continue }
            let start = place(line.bottomLeft), end = place(line.bottomRight), top = place(line.topLeft)
            let width = hypot(end.x - start.x, end.y - start.y)
            let height = hypot(top.x - start.x, top.y - start.y)
            let typeset = CTLineCreateWithAttributedString(NSAttributedString(
                string: string, attributes: [.init(kCTFontAttributeName as String): font]))
            let natural = CTLineGetTypographicBounds(typeset, nil, nil, nil)
            guard width > 0.5, height > 0.5, natural > 0 else { continue }

            let scaleY = height / (ascent + descent)
            context.saveGState()
            context.translateBy(x: start.x, y: start.y)
            context.rotate(by: atan2(end.y - start.y, end.x - start.x))
            context.translateBy(x: 0, y: descent * scaleY)
            context.scaleBy(x: width / natural, y: scaleY)
            context.textPosition = .zero
            CTLineDraw(typeset, context)
            context.restoreGState()
        }
    }

    /// Vision blocks its thread while it works, so it runs beside Swift's cooperative pool, not on it.
    static func offload<T: Sendable>(_ work: @escaping @Sendable () throws -> T) async throws -> T {
        try await withCheckedThrowingContinuation { continuation in
            DispatchQueue.global(qos: .userInitiated).async {
                continuation.resume(with: Result { try autoreleasepool { try work() } })
            }
        }
    }
}

/// Lets the window explain the one wait that a new installation can have.
@MainActor
final class RecognitionStatus: ObservableObject {
    static let shared = RecognitionStatus()
    @Published var isReady = false
    /// A document turned out to have picture-only pages, so it needs recognition too.
    @Published var isWanted = false
}
