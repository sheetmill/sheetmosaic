// WebKit's picture of an HTML page, for capture/fit_page.py.
//
//   swiftc -O page_picture.swift -o page_picture
//   page_picture PAGE.html OUT.png WIDTH HEIGHT
//
// Loads the local page in a WKWebView (the WebKit macOS ships) WIDTH by HEIGHT CSS pixels, waits
// until its fonts are loaded, and writes the picture at 1.5 view points a CSS pixel: 3 image
// pixels on a display of scale 2, so 4 a sheet point. Prints the picture's size and WebKit's
// version. Opens no window and touches no other program.
import AppKit
import WebKit

let args = CommandLine.arguments
if args.count != 5 {
    print("usage: page_picture PAGE.html OUT.png WIDTH HEIGHT")
    exit(2)
}
let width = Double(args[3]) ?? 0
let height = Double(args[4]) ?? 0
let page = URL(fileURLWithPath: args[1])
let out = URL(fileURLWithPath: args[2])

final class Pictures: NSObject, WKNavigationDelegate {
    func webView(_ webView: WKWebView, didFinish navigation: WKNavigation!) {
        webView.callAsyncJavaScript(
            "await document.fonts.ready; return document.fonts.size;", arguments: [:], in: nil,
            in: .page
        ) { _ in
            DispatchQueue.main.asyncAfter(deadline: .now() + 0.5) { self.take(webView) }
        }
    }

    func take(_ webView: WKWebView) {
        let config = WKSnapshotConfiguration()
        config.rect = CGRect(x: 0, y: 0, width: width, height: height)
        config.snapshotWidth = NSNumber(value: width * 1.5)
        webView.takeSnapshot(with: config) { image, error in
            guard let tiff = image?.tiffRepresentation, let bitmap = NSBitmapImageRep(data: tiff),
                let png = bitmap.representation(using: .png, properties: [:]),
                (try? png.write(to: out)) != nil
            else {
                print("no picture: \(String(describing: error))")
                exit(1)
            }
            let webkit = Bundle(for: WKWebView.self).infoDictionary?["CFBundleVersion"] ?? "?"
            print("\(bitmap.pixelsWide)x\(bitmap.pixelsHigh) \(webkit)")
            exit(0)
        }
    }
}

let app = NSApplication.shared
let view = WKWebView(frame: NSRect(x: 0, y: 0, width: width, height: height))
let pictures = Pictures()
view.navigationDelegate = pictures
view.loadFileURL(page, allowingReadAccessTo: page.deletingLastPathComponent())
DispatchQueue.main.asyncAfter(deadline: .now() + 30) {
    print("no picture within 30 seconds")
    exit(1)
}
app.run()
