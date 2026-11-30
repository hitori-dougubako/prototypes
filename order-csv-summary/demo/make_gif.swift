// 動画（.mov / .mp4）から GIF を作る。macOS にもとから入っている機能だけを使う。
// 使い方: swift demo/make_gif.swift 入力.mov 出力.gif [横幅=720] [1秒あたりのコマ数=4]
import AVFoundation
import ImageIO
import UniformTypeIdentifiers

let args = CommandLine.arguments
guard args.count >= 3 else { print("使い方: swift make_gif.swift 入力.mov 出力.gif [横幅] [fps]"); exit(1) }
let width = args.count > 3 ? Double(args[3])! : 720
let fps = args.count > 4 ? Double(args[4])! : 4

let asset = AVURLAsset(url: URL(fileURLWithPath: args[1]))
let duration = CMTimeGetSeconds(asset.duration)
let gen = AVAssetImageGenerator(asset: asset)
gen.appliesPreferredTrackTransform = true
gen.maximumSize = CGSize(width: width, height: width * 2)
gen.requestedTimeToleranceBefore = .zero
gen.requestedTimeToleranceAfter = .zero

let count = Int(duration * fps)
let dest = CGImageDestinationCreateWithURL(URL(fileURLWithPath: args[2]) as CFURL,
                                           UTType.gif.identifier as CFString, count, nil)!
CGImageDestinationSetProperties(dest, [kCGImagePropertyGIFDictionary: [kCGImagePropertyGIFLoopCount: 0]] as CFDictionary)
let frameProps = [kCGImagePropertyGIFDictionary: [kCGImagePropertyGIFDelayTime: 1.0 / fps]] as CFDictionary
for i in 0..<count {
    let t = CMTime(seconds: Double(i) / fps, preferredTimescale: 600)
    if let img = try? gen.copyCGImage(at: t, actualTime: nil) {
        CGImageDestinationAddImage(dest, img, frameProps)
    }
}
if CGImageDestinationFinalize(dest) { print("GIFを作りました: \(args[2])（\(count)コマ）") } else { print("GIFを作れませんでした"); exit(1) }
