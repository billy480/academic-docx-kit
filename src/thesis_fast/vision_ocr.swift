import Foundation
import ImageIO
import Vision

func recognizeImage(at path: String) throws -> [[String: Any]] {
    let url = URL(fileURLWithPath: path) as CFURL
    guard let source = CGImageSourceCreateWithURL(url, nil),
          let cgImage = CGImageSourceCreateImageAtIndex(source, 0, nil) else {
        throw NSError(
            domain: "VisionOCR",
            code: 1,
            userInfo: [NSLocalizedDescriptionKey: "Cannot decode image"]
        )
    }

    let width = CGFloat(cgImage.width)
    let height = CGFloat(cgImage.height)
    let request = VNRecognizeTextRequest()
    request.recognitionLevel = .accurate
    request.recognitionLanguages = ["en-US", "zh-Hans"]
    request.usesLanguageCorrection = true

    let handler = VNImageRequestHandler(cgImage: cgImage, options: [:])
    try handler.perform([request])

    var boxes: [[String: Any]] = []
    for observation in request.results ?? [] {
        guard let candidate = observation.topCandidates(1).first else { continue }
        let rect = observation.boundingBox
        let left = max(0, min(width, (rect.origin.x * width).rounded()))
        let right = max(0, min(width, ((rect.origin.x + rect.width) * width).rounded()))
        let top = max(0, min(height, ((1 - rect.origin.y - rect.height) * height).rounded()))
        let bottom = max(0, min(height, ((1 - rect.origin.y) * height).rounded()))
        boxes.append([
            "text": candidate.string,
            "confidence": Double(candidate.confidence),
            "bbox": [Int(left), Int(top), Int(right), Int(bottom)],
        ])
    }
    return boxes
}

var output: [[String: Any]] = []
for (index, path) in CommandLine.arguments.dropFirst().enumerated() {
    autoreleasepool {
        do {
            let results = try recognizeImage(at: path)
            output.append(["index": index, "results": results])
        } catch {
            output.append([
                "index": index,
                "results": [],
                "error": String(describing: type(of: error)),
            ])
        }
    }
}

let data = try JSONSerialization.data(withJSONObject: output, options: [])
FileHandle.standardOutput.write(data)
FileHandle.standardOutput.write(Data([0x0A]))
