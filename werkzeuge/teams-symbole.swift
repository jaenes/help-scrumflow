// Erzeugt die Teams-App-Symbole aus dem HeLP-Baum.
// Aufruf: swift werkzeuge/teams-symbole.swift assets/baum-gross.png teams
// color.png  192×192: weißer Baum auf Violett (Methodenbox: Magenta)
// outline.png 32×32:  weißer Umriss auf transparentem Grund (Vorgabe von Teams)
import AppKit

let args = CommandLine.arguments
let quelle = NSBitmapImageRep(data: NSImage(contentsOfFile: args[1])!.tiffRepresentation!)!
let ziel = args[2]

// Maske: alles, was nicht weiß/transparent ist, gehört zum Baum
func maske(_ x: Int, _ y: Int) -> CGFloat {
  guard let c = quelle.colorAt(x: x, y: y)?.usingColorSpace(.deviceRGB) else { return 0 }
  let hell = (c.redComponent + c.greenComponent + c.blueComponent) / 3
  let pink = c.redComponent > 0.8 && c.greenComponent < 0.4
  return c.alphaComponent * (pink ? 1 : max(0, min(1, (0.85 - hell) / 0.5)))
}
let w = quelle.pixelsWide, h = quelle.pixelsHigh
let weiss = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: w, pixelsHigh: h, bitsPerSample: 8, samplesPerPixel: 4, hasAlpha: true, isPlanar: false, colorSpaceName: .deviceRGB, bytesPerRow: 0, bitsPerPixel: 0)!
for y in 0..<h { for x in 0..<w { weiss.setColor(NSColor(deviceRed: 1, green: 1, blue: 1, alpha: maske(x, y)), atX: x, y: y) } }
let baum = NSImage(size: NSSize(width: w, height: h)); baum.addRepresentation(weiss)

func speichere(_ groesse: Int, _ name: String, hintergrund: NSColor?, rand: CGFloat) {
  let rep = NSBitmapImageRep(bitmapDataPlanes: nil, pixelsWide: groesse, pixelsHigh: groesse, bitsPerSample: 8, samplesPerPixel: 4, hasAlpha: true, isPlanar: false, colorSpaceName: .deviceRGB, bytesPerRow: 0, bitsPerPixel: 0)!
  NSGraphicsContext.saveGraphicsState()
  NSGraphicsContext.current = NSGraphicsContext(bitmapImageRep: rep)
  let g = CGFloat(groesse)
  if let hg = hintergrund { hg.setFill(); NSRect(x: 0, y: 0, width: g, height: g).fill() }
  let s = g * (1 - 2 * rand), seitenv = CGFloat(w) / CGFloat(h)
  let bw = seitenv >= 1 ? s : s * seitenv, bh = seitenv >= 1 ? s / seitenv : s
  baum.draw(in: NSRect(x: (g - bw) / 2, y: (g - bh) / 2, width: bw, height: bh))
  NSGraphicsContext.restoreGraphicsState()
  try! rep.representation(using: .png, properties: [:])!.write(to: URL(fileURLWithPath: "\(ziel)/\(name)"))
}
speichere(192, "color.png", hintergrund: NSColor(deviceRed: 91/255, green: 91/255, blue: 214/255, alpha: 1), rand: 0.17)
speichere(32, "outline.png", hintergrund: nil, rand: 0.04)
print("Symbole in \(ziel) geschrieben")
