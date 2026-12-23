// make_icon.swift — procedurally draws the "Omnifolio" app icon.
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

    /// Fills a shape with a soft shadow and a slightly slanted top-to-bottom gradient.
    func fill(_ path: CGPath, _ top: UInt32, _ bottom: UInt32, dy: CGFloat = 10, blur: CGFloat = 24, alpha: CGFloat = 0.28) {
        let b = path.boundingBox
        ctx.saveGState()
        ctx.setShadow(offset: CGSize(width: 0, height: -dy * k), blur: blur * k, color: rgb(0x0A1030, alpha))
        ctx.addPath(path); ctx.setFillColor(rgb(bottom)); ctx.fillPath()
        ctx.restoreGState()
        ctx.saveGState()
        ctx.addPath(path); ctx.clip()
        ctx.drawLinearGradient(gradient(top, bottom),
                               start: CGPoint(x: b.minX, y: b.maxY), end: CGPoint(x: b.minX + b.width * 0.3, y: b.minY),
                               options: [.drawsBeforeStartLocation, .drawsAfterEndLocation])
        ctx.restoreGState()
    }

    // ---- Body ----
    let body = squirclePath(CGRect(x: 100, y: 100, width: 824, height: 824))
    fill(body, 0x3B3F8F, 0x1A1C4B, dy: 14, blur: 32, alpha: 0.32)
    ctx.addPath(body); ctx.setStrokeColor(rgb(0x000000, 0.10)); ctx.setLineWidth(2); ctx.strokePath()

    // ---- One coloured sheet per kind of file, fanned out around a point below the page ----
    let sheets: [(degrees: CGFloat, top: UInt32, bottom: UInt32)] = [
        (23, 0x4A9BFF, 0x1F63E0),      // documents
        (11.5, 0x4FD69A, 0x17A673),    // photos
        (-23, 0xFF6B63, 0xE0322E),     // PDFs
        (-11.5, 0xFFB145, 0xF47B20),   // presentations
    ]
    for sheet in sheets {
        ctx.saveGState()
        ctx.translateBy(x: 512, y: 60)
        ctx.rotate(by: sheet.degrees * .pi / 180)
        fill(rounded(CGRect(x: -132, y: 270, width: 264, height: 410), 34), sheet.top, sheet.bottom)
        ctx.restoreGState()
    }

    // ---- The page they become ----
    fill(rounded(CGRect(x: 367, y: 262, width: 290, height: 500), 36), 0xFFFFFF, 0xE9EDF7, dy: 12, blur: 34, alpha: 0.42)
    if px > 64 {   // too fine for the small sizes
        ctx.setFillColor(rgb(0xBFC6DA))
        for (i, width) in [CGFloat(204), 204, 132].enumerated() {
            ctx.addPath(rounded(CGRect(x: 410, y: 656 - CGFloat(i) * 62, width: width, height: 26), 13)); ctx.fillPath()
        }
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
