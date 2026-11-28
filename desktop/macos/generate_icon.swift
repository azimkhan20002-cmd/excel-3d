import AppKit
import CoreGraphics

guard CommandLine.arguments.count > 1 else {
    fputs("Usage: generate_icon.swift <output_png_path>\n", stderr)
    exit(1)
}

let outputPath = CommandLine.arguments[1]
let size: CGFloat = 1024

guard let bitmap = NSBitmapImageRep(
    bitmapDataPlanes: nil,
    pixelsWide: Int(size),
    pixelsHigh: Int(size),
    bitsPerSample: 8,
    samplesPerPixel: 4,
    hasAlpha: true,
    isPlanar: false,
    colorSpaceName: .deviceRGB,
    bytesPerRow: 0,
    bitsPerPixel: 0
) else {
    fputs("Failed to allocate bitmap\n", stderr)
    exit(1)
}

NSGraphicsContext.saveGraphicsState()
let nsCtx = NSGraphicsContext(bitmapImageRep: bitmap)!
NSGraphicsContext.current = nsCtx
let ctx = nsCtx.cgContext
ctx.setAllowsAntialiasing(true)
ctx.setShouldAntialias(true)

// macOS squircle padding
let inset: CGFloat = 76
let rect = CGRect(x: inset, y: inset, width: size - inset * 2, height: size - inset * 2)
let radius: CGFloat = 196
let rounded = CGPath(roundedRect: rect, cornerWidth: radius, cornerHeight: radius, transform: nil)

// Drop shadow
ctx.saveGState()
ctx.setShadow(offset: CGSize(width: 0, height: -18), blur: 36, color: NSColor(calibratedWhite: 0, alpha: 0.42).cgColor)
ctx.addPath(rounded)
ctx.setFillColor(NSColor(calibratedRed: 0.06, green: 0.36, blue: 0.20, alpha: 1.0).cgColor)
ctx.fillPath()
ctx.restoreGState()

// Clip to rounded icon
ctx.saveGState()
ctx.addPath(rounded)
ctx.clip()

// Deep executive Excel emerald background gradient
let cs = CGColorSpaceCreateDeviceRGB()
let bgColors = [
    CGColor(colorSpace: cs, components: [0.04, 0.23, 0.14, 1.0])!,
    CGColor(colorSpace: cs, components: [0.06, 0.45, 0.25, 1.0])!,
    CGColor(colorSpace: cs, components: [0.10, 0.62, 0.36, 1.0])!
] as CFArray
let bgGrad = CGGradient(colorsSpace: cs, colors: bgColors, locations: [0.0, 0.55, 1.0])!
ctx.drawLinearGradient(bgGrad, start: CGPoint(x: rect.minX, y: rect.minY), end: CGPoint(x: rect.maxX, y: rect.maxY), options: [])

// Subtle top highlight glow
let glowColors = [
    CGColor(colorSpace: cs, components: [1, 1, 1, 0.22])!,
    CGColor(colorSpace: cs, components: [1, 1, 1, 0.0])!
] as CFArray
let glowGrad = CGGradient(colorsSpace: cs, colors: glowColors, locations: [0.0, 1.0])!
ctx.drawRadialGradient(
    glowGrad,
    startCenter: CGPoint(x: size * 0.35, y: size * 0.85),
    startRadius: 20,
    endCenter: CGPoint(x: size * 0.35, y: size * 0.85),
    endRadius: 560,
    options: []
)

// Isometric 3D glass floor plinth
func iso(_ gx: CGFloat, _ gy: CGFloat, _ gz: CGFloat) -> CGPoint {
    let originX: CGFloat = size * 0.50
    let originY: CGFloat = size * 0.36
    let tileW: CGFloat = 112
    let tileH: CGFloat = 58
    let x = originX + (gx - gz) * tileW
    let y = originY + (gx + gz) * tileH + gy * 92
    return CGPoint(x: x, y: y)
}

func fillPoly(_ pts: [CGPoint], _ color: NSColor, stroke: NSColor? = nil, lineWidth: CGFloat = 2) {
    ctx.beginPath()
    ctx.move(to: pts[0])
    for p in pts.dropFirst() { ctx.addLine(to: p) }
    ctx.closePath()
    ctx.setFillColor(color.cgColor)
    ctx.fillPath()
    if let s = stroke {
        ctx.beginPath()
        ctx.move(to: pts[0])
        for p in pts.dropFirst() { ctx.addLine(to: p) }
        ctx.closePath()
        ctx.setStrokeColor(s.cgColor)
        ctx.setLineWidth(lineWidth)
        ctx.strokePath()
    }
}

// Extruded plinth base
let p0 = iso(-1.8, 0, -1.8)
let p1 = iso(1.8, 0, -1.8)
let p2 = iso(1.8, 0, 1.8)
let p3 = iso(-1.8, 0, 1.8)
let b0 = iso(-1.8, -0.35, -1.8)
let b1 = iso(1.8, -0.35, -1.8)
let b3 = iso(-1.8, -0.35, 1.8)

fillPoly([p3, p0, b0, b3], NSColor(calibratedRed: 0.04, green: 0.14, blue: 0.10, alpha: 0.88))
fillPoly([p0, p1, b1, b0], NSColor(calibratedRed: 0.02, green: 0.10, blue: 0.08, alpha: 0.92))
fillPoly([p0, p1, p2, p3], NSColor(calibratedRed: 0.07, green: 0.24, blue: 0.17, alpha: 0.78),
         stroke: NSColor(calibratedRed: 0.55, green: 0.96, blue: 0.76, alpha: 0.55), lineWidth: 4)

// Draw 3x3 rising 3D Excel pillars (back-to-front by gx + gz descending)
struct Bar {
    let gx: CGFloat
    let gz: CGFloat
    let h: CGFloat
    let top: NSColor
    let left: NSColor
    let right: NSColor
}

let bars: [Bar] = [
    Bar(gx: 1.0, gz: 1.0, h: 3.3, top: NSColor(calibratedRed: 0.48, green: 0.96, blue: 1.00, alpha: 1), left: NSColor(calibratedRed: 0.18, green: 0.75, blue: 0.92, alpha: 1), right: NSColor(calibratedRed: 0.09, green: 0.52, blue: 0.76, alpha: 1)),
    Bar(gx: 0.0, gz: 1.0, h: 2.3, top: NSColor(calibratedRed: 0.45, green: 0.96, blue: 0.75, alpha: 1), left: NSColor(calibratedRed: 0.16, green: 0.78, blue: 0.54, alpha: 1), right: NSColor(calibratedRed: 0.08, green: 0.56, blue: 0.37, alpha: 1)),
    Bar(gx: 1.0, gz: 0.0, h: 2.6, top: NSColor(calibratedRed: 0.52, green: 0.98, blue: 0.85, alpha: 1), left: NSColor(calibratedRed: 0.20, green: 0.82, blue: 0.68, alpha: 1), right: NSColor(calibratedRed: 0.10, green: 0.60, blue: 0.50, alpha: 1)),
    Bar(gx: -1.0, gz: 1.0, h: 1.5, top: NSColor(calibratedRed: 0.60, green: 0.97, blue: 0.72, alpha: 1), left: NSColor(calibratedRed: 0.22, green: 0.76, blue: 0.48, alpha: 1), right: NSColor(calibratedRed: 0.12, green: 0.55, blue: 0.33, alpha: 1)),
    Bar(gx: 0.0, gz: 0.0, h: 1.9, top: NSColor(calibratedRed: 0.55, green: 0.98, blue: 0.78, alpha: 1), left: NSColor(calibratedRed: 0.20, green: 0.80, blue: 0.56, alpha: 1), right: NSColor(calibratedRed: 0.10, green: 0.58, blue: 0.40, alpha: 1)),
    Bar(gx: 1.0, gz: -1.0, h: 1.7, top: NSColor(calibratedRed: 0.98, green: 0.84, blue: 0.35, alpha: 1), left: NSColor(calibratedRed: 0.88, green: 0.66, blue: 0.16, alpha: 1), right: NSColor(calibratedRed: 0.68, green: 0.47, blue: 0.09, alpha: 1)),
    Bar(gx: -1.0, gz: 0.0, h: 1.1, top: NSColor(calibratedRed: 0.68, green: 0.97, blue: 0.78, alpha: 1), left: NSColor(calibratedRed: 0.26, green: 0.78, blue: 0.52, alpha: 1), right: NSColor(calibratedRed: 0.14, green: 0.56, blue: 0.35, alpha: 1)),
    Bar(gx: 0.0, gz: -1.0, h: 1.3, top: NSColor(calibratedRed: 0.60, green: 0.96, blue: 0.75, alpha: 1), left: NSColor(calibratedRed: 0.22, green: 0.76, blue: 0.50, alpha: 1), right: NSColor(calibratedRed: 0.12, green: 0.54, blue: 0.34, alpha: 1)),
    Bar(gx: -1.0, gz: -1.0, h: 0.8, top: NSColor(calibratedRed: 0.74, green: 0.98, blue: 0.82, alpha: 1), left: NSColor(calibratedRed: 0.30, green: 0.80, blue: 0.56, alpha: 1), right: NSColor(calibratedRed: 0.18, green: 0.60, blue: 0.38, alpha: 1))
]

let half: CGFloat = 0.34
for b in bars.sorted(by: { ($0.gx + $0.gz) > ($1.gx + $1.gz) }) {
    let b00 = iso(b.gx - half, 0, b.gz - half)
    let b10 = iso(b.gx + half, 0, b.gz - half)
    let b01 = iso(b.gx - half, 0, b.gz + half)
    let t00 = iso(b.gx - half, b.h, b.gz - half)
    let t10 = iso(b.gx + half, b.h, b.gz - half)
    let t11 = iso(b.gx + half, b.h, b.gz + half)
    let t01 = iso(b.gx - half, b.h, b.gz + half)

    // Left visible face (x = gx - half)
    fillPoly([b01, b00, t00, t01], b.left, stroke: NSColor(calibratedWhite: 1, alpha: 0.18), lineWidth: 2)
    // Right visible face (z = gz - half)
    fillPoly([b00, b10, t10, t00], b.right, stroke: NSColor(calibratedWhite: 1, alpha: 0.14), lineWidth: 2)
    // Top face
    fillPoly([t00, t10, t11, t01], b.top, stroke: NSColor(calibratedWhite: 1, alpha: 0.72), lineWidth: 3)
}

// Top-left crisp "X 3D" badge
let badgeRect = CGRect(x: rect.minX + 54, y: rect.maxY - 196, width: 256, height: 136)
let badgePath = CGPath(roundedRect: badgeRect, cornerWidth: 34, cornerHeight: 34, transform: nil)
ctx.saveGState()
ctx.setShadow(offset: CGSize(width: 0, height: -8), blur: 18, color: NSColor(calibratedWhite: 0, alpha: 0.35).cgColor)
ctx.addPath(badgePath)
ctx.setFillColor(NSColor(calibratedWhite: 1.0, alpha: 0.96).cgColor)
ctx.fillPath()
ctx.restoreGState()

let xAttrs: [NSAttributedString.Key: Any] = [
    .font: NSFont.systemFont(ofSize: 82, weight: .black),
    .foregroundColor: NSColor(calibratedRed: 0.06, green: 0.44, blue: 0.24, alpha: 1.0)
]
let dAttrs: [NSAttributedString.Key: Any] = [
    .font: NSFont.systemFont(ofSize: 44, weight: .heavy),
    .foregroundColor: NSColor(calibratedRed: 0.08, green: 0.56, blue: 0.33, alpha: 1.0)
]
NSString(string: "X").draw(at: CGPoint(x: badgeRect.minX + 34, y: badgeRect.minY + 20), withAttributes: xAttrs)
NSString(string: "3D").draw(at: CGPoint(x: badgeRect.minX + 124, y: badgeRect.minY + 38), withAttributes: dAttrs)

// Outer subtle inner border
ctx.addPath(rounded)
ctx.setStrokeColor(NSColor(calibratedWhite: 1, alpha: 0.25).cgColor)
ctx.setLineWidth(6)
ctx.strokePath()
ctx.restoreGState()

NSGraphicsContext.restoreGraphicsState()

guard let png = bitmap.representation(using: .png, properties: [:]) else {
    fputs("Failed to encode PNG\n", stderr)
    exit(1)
}
try png.write(to: URL(fileURLWithPath: outputPath))
print("Icon PNG generated:", outputPath)
