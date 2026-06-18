#!/usr/bin/env swift
import Vision
import AppKit
import Foundation

// 用法: swift ocr_vision.swift <image_path>
guard CommandLine.arguments.count > 1 else {
    print("用法: swift ocr_vision.swift <image_path>")
    exit(1)
}

let imagePath = CommandLine.arguments[1]

// 加载图片
guard let image = NSImage(contentsOfFile: imagePath),
      let cgImage = image.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
    print("ERROR: 无法加载图片 \(imagePath)")
    exit(1)
}

// 创建文字识别请求
let request = VNRecognizeTextRequest()
request.recognitionLanguages = ["zh-Hans", "en"]
request.recognitionLevel = .accurate
request.usesLanguageCorrection = true

// 执行识别
let handler = VNImageRequestHandler(cgImage: cgImage, options: [:])
do {
    try handler.perform([request])
} catch {
    print("ERROR: OCR失败 \(error.localizedDescription)")
    exit(1)
}

// 输出结果
guard let observations = request.results else {
    print("(未识别出文字)")
    exit(0)
}

var lines: [String] = []
for obs in observations {
    if let topCandidate = obs.topCandidates(1).first {
        let text = topCandidate.string.trimmingCharacters(in: .whitespacesAndNewlines)
        if !text.isEmpty {
            lines.append(text)
        }
    }
}

if lines.isEmpty {
    print("(未识别出文字)")
} else {
    print(lines.joined(separator: "\n"))
}
