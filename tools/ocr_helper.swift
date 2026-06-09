// ocr_helper.swift
// 用途：调用 macOS Vision Framework 对图片进行 OCR 文字识别，输出 JSON 结果
//
// 使用方法：
//   ./ocr_helper <图片路径>
//
// 输出：JSON 数组，每个元素包含识别到的文字和位置信息
//
// 编译方式：
//   swiftc ocr_helper.swift -o ocr_helper -framework Foundation -framework Vision -framework AppKit
//
// Vision 框架说明：
//   VNRecognizeTextRequest：苹果官方 OCR 请求，精度高，支持中英文
//   recognitionLevel = .accurate：使用精度优先（而非速度优先）模式
//   boundingBox：归一化坐标，原点在左下角（y 轴朝上），范围 [0, 1]
//   需要注意：图像坐标系原点在左上角，所以需要翻转 y 坐标

import Foundation
import Vision
import AppKit

// ============================================================
// 1. 读取命令行参数
// ============================================================
guard CommandLine.arguments.count >= 2 else {
    fputs("用法: ocr_helper <图片路径>\n", stderr)
    exit(1)
}
let imagePath = CommandLine.arguments[1]

// ============================================================
// 2. 加载图片
// ============================================================
guard let nsImage = NSImage(contentsOfFile: imagePath) else {
    fputs("错误: 无法加载图片: \(imagePath)\n", stderr)
    exit(1)
}

// NSImage → CGImage（Vision 需要 CGImage 格式）
guard let cgImage = nsImage.cgImage(forProposedRect: nil, context: nil, hints: nil) else {
    fputs("错误: 无法转换为 CGImage\n", stderr)
    exit(1)
}

// ============================================================
// 3. 创建 Vision OCR 请求
// ============================================================
let request = VNRecognizeTextRequest()

// .accurate 模式：精度优先（处理时间稍长，但识别率更高）
// 对简历场景（字体清晰、字号较大）建议使用此模式
request.recognitionLevel = .accurate

// 启用语言校正（利用语言模型提高识别准确度）
request.usesLanguageCorrection = true

// 支持的语言：简体中文、繁体中文、英文
// 注意：需要按重要性排序，排在前面的语言优先级更高
request.recognitionLanguages = ["zh-Hans", "zh-Hant", "en-US"]

// ============================================================
// 4. 执行识别
// ============================================================
let handler = VNImageRequestHandler(cgImage: cgImage, options: [:])
do {
    try handler.perform([request])
} catch {
    fputs("错误: OCR 执行失败: \(error)\n", stderr)
    exit(1)
}

// ============================================================
// 5. 提取识别结果并输出 JSON
// ============================================================
var results: [[String: Any]] = []

if let observations = request.results as? [VNRecognizedTextObservation] {
    for observation in observations {
        // 取置信度最高的候选（一般取 top 1 即可）
        guard let candidate = observation.topCandidates(1).first else { continue }
        
        let bbox = observation.boundingBox
        // bbox 是归一化坐标：origin 在左下角，y 轴朝上
        // x: [0,1]，y: [0,1]（从下往上）
        // 注意：图像坐标系 y 轴朝下，所以需要翻转：y_img = 1 - (y + height)
        
        results.append([
            "text": candidate.string,
            "confidence": Double(candidate.confidence),
            // 以下是归一化坐标（Vision 原始值），Python 侧负责坐标转换
            "norm_x": Double(bbox.minX),
            "norm_y": Double(bbox.minY),         // Vision 坐标：从底部算起
            "norm_w": Double(bbox.width),
            "norm_h": Double(bbox.height)
        ])
    }
}

// 序列化为 JSON 字符串输出到 stdout
do {
    let jsonData = try JSONSerialization.data(withJSONObject: results, options: .prettyPrinted)
    if let jsonStr = String(data: jsonData, encoding: .utf8) {
        print(jsonStr)
    }
} catch {
    fputs("错误: JSON 序列化失败: \(error)\n", stderr)
    exit(1)
}
