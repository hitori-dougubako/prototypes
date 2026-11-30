// 録画（.mov）の上下を切り落として、縮小した .mp4 にする。macOS にもとから入っている機能だけを使う。
// 使い方: swift demo/crop_to_mp4.swift 入力.mov 出力.mp4 上から切る量 下から切る量 [縮小率=0.5]
// 切る量は、録画のピクセル数（Retinaなら画面の見た目の2倍）で指定する。
import AVFoundation
import CoreImage

let a = CommandLine.arguments
guard a.count >= 5 else { print("使い方: swift crop_to_mp4.swift 入力.mov 出力.mp4 上 下 [縮小率]"); exit(1) }
let top = CGFloat(Double(a[3])!), bottom = CGFloat(Double(a[4])!)
let scale = CGFloat(a.count > 5 ? Double(a[5])! : 0.5)

let asset = AVURLAsset(url: URL(fileURLWithPath: a[1]))
let track = asset.tracks(withMediaType: .video)[0]
let size = track.naturalSize
let h = size.height - top - bottom
// CIImage は左下が原点なので、下から切る量が y になる
let crop = CGRect(x: 0, y: bottom, width: size.width, height: h)
let outW = (size.width * scale / 2).rounded() * 2, outH = (h * scale / 2).rounded() * 2

let comp = AVMutableVideoComposition(asset: asset) { req in
    let img = req.sourceImage.cropped(to: crop)
        .transformed(by: CGAffineTransform(translationX: 0, y: -bottom))
        .transformed(by: CGAffineTransform(scaleX: scale, y: scale))
    req.finish(with: img, context: nil)
}
comp.renderSize = CGSize(width: outW, height: outH)

let out = URL(fileURLWithPath: a[2])
try? FileManager.default.removeItem(at: out)
let ex = AVAssetExportSession(asset: asset, presetName: AVAssetExportPresetHighestQuality)!
ex.outputURL = out
ex.outputFileType = .mp4
ex.videoComposition = comp
let sem = DispatchSemaphore(value: 0)
ex.exportAsynchronously { sem.signal() }
sem.wait()
if ex.status == .completed { print("MP4を作りました: \(a[2])（\(Int(outW))×\(Int(outH))）") }
else { print("失敗: \(String(describing: ex.error))"); exit(1) }
