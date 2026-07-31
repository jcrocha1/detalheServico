import Foundation
import CoreGraphics
import Vision

if CommandLine.arguments.count < 2 {
    fputs("usage: ocr_pdf.swift PDF [page] [--out output.txt]\n", stderr)
    exit(2)
}

let url = URL(fileURLWithPath: CommandLine.arguments[1])
var pageArg: Int? = nil
var outputURL: URL? = nil
var argIndex = 2
while argIndex < CommandLine.arguments.count {
    let arg = CommandLine.arguments[argIndex]
    if arg == "--out", argIndex + 1 < CommandLine.arguments.count {
        outputURL = URL(fileURLWithPath: CommandLine.arguments[argIndex + 1])
        argIndex += 2
    } else if let page = Int(arg) {
        pageArg = page
        argIndex += 1
    } else {
        argIndex += 1
    }
}

guard let doc = CGPDFDocument(url as CFURL) else {
    fputs("could not open PDF\n", stderr)
    exit(1)
}

func render(page: CGPDFPage, scale: CGFloat = 3.0) -> CGImage? {
    let box = page.getBoxRect(.mediaBox)
    let width = Int(box.width * scale)
    let height = Int(box.height * scale)
    let colorSpace = CGColorSpaceCreateDeviceRGB()
    guard let ctx = CGContext(
        data: nil,
        width: width,
        height: height,
        bitsPerComponent: 8,
        bytesPerRow: 0,
        space: colorSpace,
        bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue
    ) else { return nil }
    ctx.setFillColor(CGColor(gray: 1, alpha: 1))
    ctx.fill(CGRect(x: 0, y: 0, width: width, height: height))
    ctx.saveGState()
    ctx.scaleBy(x: scale, y: scale)
    ctx.translateBy(x: -box.origin.x, y: -box.origin.y)
    ctx.drawPDFPage(page)
    ctx.restoreGState()
    return ctx.makeImage()
}

func recognize(_ image: CGImage) throws -> [(String, CGRect)] {
    var last: [(String, CGRect)] = []
    for attempt in 0..<4 {
        let request = VNRecognizeTextRequest()
        request.recognitionLevel = .accurate
        request.usesLanguageCorrection = true
        request.recognitionLanguages = ["pt-BR", "en-US"]
        let handler = VNImageRequestHandler(cgImage: image, options: [:])
        try handler.perform([request])
        let obs = request.results ?? []
        last = obs.compactMap { item in
            guard let text = item.topCandidates(1).first?.string else { return nil }
            return (text, item.boundingBox)
        }
        if !last.isEmpty { break }
        if attempt < 3 { Thread.sleep(forTimeInterval: 0.5) }
    }
    return last
}

let pages: [Int]
if let p = pageArg {
    pages = [p]
} else {
    pages = Array(1...doc.numberOfPages)
}

var output: [String] = []
for pageNo in pages {
    guard let page = doc.page(at: pageNo), let image = render(page: page) else { continue }
    let items = (try? recognize(image)) ?? []
    let sorted = items.sorted {
        if abs($0.1.midY - $1.1.midY) > 0.008 { return $0.1.midY > $1.1.midY }
        return $0.1.minX < $1.1.minX
    }
    output.append("---PAGE \(pageNo)---")
    var rows: [[(String, CGRect)]] = []
    for item in sorted {
        if let last = rows.indices.last, let first = rows[last].first, abs(first.1.midY - item.1.midY) <= 0.010 {
            rows[last].append(item)
        } else {
            rows.append([item])
        }
    }
    for row in rows {
        let text = row.sorted { $0.1.minX < $1.1.minX }.map { $0.0 }.joined(separator: " | ")
        output.append(text)
    }
}

let finalText = output.joined(separator: "\n") + "\n"
if let outputURL {
    try finalText.write(to: outputURL, atomically: true, encoding: .utf8)
    print(finalText, terminator: "")
    fputs("OCR escrito em \(outputURL.path)\n", stderr)
} else {
    print(finalText, terminator: "")
}
