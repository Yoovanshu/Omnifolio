// make_icon.swift — procedurally draws the "Word to PDF" app icon.
// Usage: swiftc -O make_icon.swift -o make_icon && ./make_icon [outdir]
// Writes AppIcon.iconset/ into outdir (default: current directory).
import AppKit
import CoreGraphics
import ImageIO

let srgb = CGColorSpace(name: CGColorSpace.sRGB)!

func rgb(_ hex: UInt32, _ a: CGFloat = 1) -> CGColor {
    CGColor(colorSpace: srgb, components: [
        CGFloat((hex >> 16) & 0xFF) / 255, CGFloat((hex >> 8) & 0xFF) / 255, CGFloat(hex & 0xFF) / 255, a])!
}

func gradient(_ top: UInt32, _ bottom: UInt32) -> CGGradient {
    CGGradient(colorsSpace: srgb, colors: [rgb(top), rgb(bottom)] as CFArray, locations: [0, 1])!
}

// Apple-style continuous-corner body (superellipse, exponent ~5).
func squirclePath(_ r: CGRect, n: CGFloat = 5) -> CGPath {
    let p = CGMutablePath()
    let a = r.width / 2, b = r.height / 2, cx = r.midX, cy = r.midY
    let steps = 720
    for i in 0...steps {
        let t = CGFloat(i) / CGFloat(steps) * 2 * .pi
        let c = cos(t), s = sin(t)
        let x = cx + a * (c < 0 ? -1 : 1) * pow(abs(c), 2 / n)
        let y = cy + b * (s < 0 ? -1 : 1) * pow(abs(s), 2 / n)
        i == 0 ? p.move(to: CGPoint(x: x, y: y)) : p.addLine(to: CGPoint(x: x, y: y))
    }
    p.closeSubpath()
    return p
}

func rounded(_ r: CGRect, _ rad: CGFloat) -> CGPath {
    CGPath(roundedRect: r, cornerWidth: rad, cornerHeight: rad, transform: nil)
}

func drawText(_ ctx: CGContext, _ s: String, size: CGFloat, center: CGPoint, kern: CGFloat = 0) {
    let font = NSFont.systemFont(ofSize: size, weight: .heavy)
    let attrs: [NSAttributedString.Key: Any] = [
        .font: font, .foregroundColor: NSColor.white, .kern: kern]
    let str = NSAttributedString(string: s, attributes: attrs)
    let w = str.size().width - kern   // trailing kern removed for true centering
    let baseline = center.y - font.capHeight / 2
    NSGraphicsContext.saveGraphicsState()
    NSGraphicsContext.current = NSGraphicsContext(cgContext: ctx, flipped: false)
    str.draw(at: CGPoint(x: center.x - w / 2, y: baseline + font.descender))
    NSGraphicsContext.restoreGraphicsState()
}

func render(px: Int) -> CGImage {
    let ctx = CGContext(data: nil, width: px, height: px, bitsPerComponent: 8, bytesPerRow: 0,
                        space: srgb, bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue)!
    ctx.setAllowsAntialiasing(true); ctx.setShouldAntialias(true)
    ctx.setAllowsFontSmoothing(false)
    ctx.interpolationQuality = .high
    let k = CGFloat(px) / 1024
    ctx.scaleBy(x: k, y: k)

    // Shadows are specified in device space, so scale them by hand.
    func shadow(dy: CGFloat, blur: CGFloat, alpha: CGFloat) {
        ctx.setShadow(offset: CGSize(width: 0, height: -dy * k), blur: blur * k, color: rgb(0x000000, alpha))
    }
    func noShadow() { ctx.setShadow(offset: .zero, blur: 0, color: nil) }

    let tiny = px <= 32      // drop fine glyphs
    let small = px <= 64     // drop text lines

    // ---- Body ----
    let bodyRect = CGRect(x: 100, y: 100, width: 824, height: 824)
    let body = squirclePath(bodyRect)
    ctx.saveGState()
    shadow(dy: 14, blur: 32, alpha: 0.32)
    ctx.addPath(body); ctx.setFillColor(rgb(0xE9EDF3)); ctx.fillPath()
    ctx.restoreGState()

    ctx.saveGState()
    ctx.addPath(body); ctx.clip()
    ctx.drawLinearGradient(gradient(0xFAFBFD, 0xDCE2EB),
                           start: CGPoint(x: 512, y: 924), end: CGPoint(x: 512, y: 100), options: [])
    ctx.restoreGState()
    // hairline edge for definition
    ctx.saveGState()
    ctx.addPath(body); ctx.setStrokeColor(rgb(0x000000, 0.10)); ctx.setLineWidth(2); ctx.strokePath()
    ctx.restoreGState()

    // ---- Page ----
    let pl: CGFloat = 302, pr: CGFloat = 722, pb: CGFloat = 220, pt: CGFloat = 800, fold: CGFloat = 120
    let page = CGMutablePath()
    page.move(to: CGPoint(x: pl, y: pb + 22))
    page.addArc(tangent1End: CGPoint(x: pl, y: pb), tangent2End: CGPoint(x: pl + 22, y: pb), radius: 22)
    page.addArc(tangent1End: CGPoint(x: pr, y: pb), tangent2End: CGPoint(x: pr, y: pb + 22), radius: 22)
    page.addLine(to: CGPoint(x: pr, y: pt - fold))
    page.addLine(to: CGPoint(x: pr - fold, y: pt))
    page.addArc(tangent1End: CGPoint(x: pl, y: pt), tangent2End: CGPoint(x: pl, y: pt - 22), radius: 22)
    page.closeSubpath()

    ctx.saveGState()
    shadow(dy: 12, blur: 30, alpha: 0.28)
    ctx.addPath(page); ctx.setFillColor(rgb(0xFFFFFF)); ctx.fillPath()
    ctx.restoreGState()
    ctx.saveGState()
    ctx.addPath(page); ctx.clip()
    ctx.drawLinearGradient(gradient(0xFFFFFF, 0xF3F5F8),
                           start: CGPoint(x: 0, y: pt), end: CGPoint(x: 0, y: pb), options: [])
    ctx.restoreGState()
    ctx.saveGState()
    ctx.addPath(page); ctx.setStrokeColor(rgb(0x000000, 0.08)); ctx.setLineWidth(2); ctx.strokePath()
    ctx.restoreGState()

    // Folded corner
    let foldPath = CGMutablePath()
    foldPath.move(to: CGPoint(x: pr - fold, y: pt))
    foldPath.addLine(to: CGPoint(x: pr - fold, y: pt - fold + 14))
    foldPath.addArc(tangent1End: CGPoint(x: pr - fold, y: pt - fold), tangent2End: CGPoint(x: pr - fold + 14, y: pt - fold), radius: 14)
    foldPath.addLine(to: CGPoint(x: pr, y: pt - fold))
    foldPath.closeSubpath()
    ctx.saveGState()
    shadow(dy: 5, blur: 12, alpha: 0.22)
    ctx.addPath(foldPath); ctx.setFillColor(rgb(0xE3E7ED)); ctx.fillPath()
    ctx.restoreGState()
    ctx.saveGState()
    ctx.addPath(foldPath); ctx.clip()
    ctx.drawLinearGradient(gradient(0xF4F6F9, 0xD3D9E2),
                           start: CGPoint(x: pr - fold, y: pt), end: CGPoint(x: pr, y: pt - fold), options: [])
    ctx.restoreGState()

    // Text lines
    if !small {
        ctx.setFillColor(rgb(0xC7CDD6))
        let lx: CGFloat = 346
        for (i, w) in [CGFloat(330), 330, 220].enumerated() {
            let y = 636 - CGFloat(i) * 62
            ctx.addPath(rounded(CGRect(x: lx, y: y, width: w, height: 28), 14)); ctx.fillPath()
        }
    }

    // ---- PDF band (tag) ----
    let band = CGRect(x: 268, y: 264, width: 488, height: 190)
    let bandPath = rounded(band, 38)
    ctx.saveGState()
    shadow(dy: 10, blur: 22, alpha: 0.35)
    ctx.addPath(bandPath); ctx.setFillColor(rgb(0xD93025)); ctx.fillPath()
    ctx.restoreGState()
    ctx.saveGState()
    ctx.addPath(bandPath); ctx.clip()
    ctx.drawLinearGradient(gradient(0xF0463F, 0xD02A22),
                           start: CGPoint(x: 0, y: band.maxY), end: CGPoint(x: 0, y: band.minY), options: [])
    ctx.restoreGState()
    if !tiny {
        drawText(ctx, "PDF", size: 142, center: CGPoint(x: band.midX, y: band.midY), kern: 6)
    }

    // ---- Word badge ----
    let badge = CGRect(x: 232, y: 668, width: 190, height: 190)
    let badgePath = rounded(badge, 46)
    ctx.saveGState()
    shadow(dy: 10, blur: 22, alpha: 0.38)
    ctx.addPath(badgePath); ctx.setFillColor(rgb(0x185ABD)); ctx.fillPath()
    ctx.restoreGState()
    ctx.saveGState()
    ctx.addPath(badgePath); ctx.clip()
    ctx.drawLinearGradient(gradient(0x3A8BE0, 0x1553B3),
                           start: CGPoint(x: 0, y: badge.maxY), end: CGPoint(x: 0, y: badge.minY), options: [])
    ctx.restoreGState()
    if !tiny {
        drawText(ctx, "W", size: 140, center: CGPoint(x: badge.midX, y: badge.midY))
    }

    return ctx.makeImage()!
}

func writePNG(_ img: CGImage, to url: URL) {
    let dest = CGImageDestinationCreateWithURL(url as CFURL, "public.png" as CFString, 1, nil)!
    CGImageDestinationAddImage(dest, img, nil)
    guard CGImageDestinationFinalize(dest) else { fatalError("PNG write failed: \(url.path)") }
}

let outDir = CommandLine.arguments.count > 1
    ? URL(fileURLWithPath: CommandLine.arguments[1])
    : URL(fileURLWithPath: FileManager.default.currentDirectoryPath)
let iconset = outDir.appendingPathComponent("AppIcon.iconset")
try? FileManager.default.removeItem(at: iconset)
try FileManager.default.createDirectory(at: iconset, withIntermediateDirectories: true)

var cache: [Int: CGImage] = [:]
for base in [16, 32, 128, 256, 512] {
    for scale in [1, 2] {
        let px = base * scale
        let img = cache[px] ?? render(px: px)
        cache[px] = img
        let name = scale == 1 ? "icon_\(base)x\(base).png" : "icon_\(base)x\(base)@2x.png"
        writePNG(img, to: iconset.appendingPathComponent(name))
    }
}
print("Wrote \(iconset.path)")
