import Cocoa
import WebKit
import UniformTypeIdentifiers

// MARK: - Custom Offline Scheme Handler (excel3d://app/...)
final class AppSchemeHandler: NSObject, WKURLSchemeHandler {
    private let webRoot: URL

    init(webRoot: URL) {
        self.webRoot = webRoot
        super.init()
    }

    func webView(_ webView: WKWebView, start urlSchemeTask: WKURLSchemeTask) {
        let reqPath = urlSchemeTask.request.url?.path ?? "/"
        let cleanRel = (reqPath == "/" || reqPath.isEmpty) ? "index.html" : String(reqPath.dropFirst())
        let targetURL = webRoot.appendingPathComponent(cleanRel).standardizedFileURL

        guard targetURL.path.hasPrefix(webRoot.standardizedFileURL.path),
              let data = try? Data(contentsOf: targetURL) else {
            let resp = HTTPURLResponse(
                url: urlSchemeTask.request.url ?? URL(string: "excel3d://app/")!,
                statusCode: 404,
                httpVersion: "HTTP/1.1",
                headerFields: ["Content-Type": "text/plain"]
            )!
            urlSchemeTask.didReceive(resp)
            urlSchemeTask.didReceive(Data("Not Found".utf8))
            urlSchemeTask.didFinish()
            return
        }

        let mime = mimeType(for: targetURL.pathExtension.lowercased())
        let resp = HTTPURLResponse(
            url: urlSchemeTask.request.url ?? URL(string: "excel3d://app/index.html")!,
            statusCode: 200,
            httpVersion: "HTTP/1.1",
            headerFields: [
                "Content-Type": mime,
                "Content-Length": "\(data.count)",
                "Cache-Control": "no-cache"
            ]
        )!
        urlSchemeTask.didReceive(resp)
        urlSchemeTask.didReceive(data)
        urlSchemeTask.didFinish()
    }

    func webView(_ webView: WKWebView, stop urlSchemeTask: WKURLSchemeTask) {}

    private func mimeType(for ext: String) -> String {
        switch ext {
        case "html": return "text/html; charset=utf-8"
        case "css":  return "text/css; charset=utf-8"
        case "js":   return "application/javascript; charset=utf-8"
        case "json": return "application/json; charset=utf-8"
        case "svg":  return "image/svg+xml"
        case "png":  return "image/png"
        default:     return "application/octet-stream"
        }
    }
}

// MARK: - Native Window Controller
final class Excel3DWindowController: NSWindowController, WKUIDelegate, WKScriptMessageHandler, WKNavigationDelegate {
    let webView: WKWebView

    init(webRoot: URL) {
        let config = WKWebViewConfiguration()
        config.setURLSchemeHandler(AppSchemeHandler(webRoot: webRoot), forURLScheme: "excel3d")
        config.preferences.setValue(true, forKey: "developerExtrasEnabled")

        let contentController = WKUserContentController()

        // Bridge CSV downloads directly to native macOS NSSavePanel
        let bridgeScript = """
        (function() {
          window.__excel3dNativeDesktop = true;
          const origClick = HTMLAnchorElement.prototype.click;
          HTMLAnchorElement.prototype.click = function() {
            if (this.download && typeof this.href === 'string' && this.href.startsWith('blob:')) {
              const filename = this.download || 'export.csv';
              fetch(this.href)
                .then(r => r.text())
                .then(content => {
                  window.webkit.messageHandlers.nativeSaveFile.postMessage({ filename, content });
                })
                .catch(() => origClick.call(this));
              return;
            }
            return origClick.call(this);
          };
        })();
        """
        contentController.addUserScript(WKUserScript(source: bridgeScript, injectionTime: .atDocumentStart, forMainFrameOnly: true))
        config.userContentController = contentController

        let frame = NSRect(x: 0, y: 0, width: 1440, height: 900)
        self.webView = WKWebView(frame: frame, configuration: config)
        self.webView.autoresizingMask = [.width, .height]
        self.webView.setValue(false, forKey: "drawsBackground")

        let window = NSWindow(
            contentRect: frame,
            styleMask: [.titled, .closable, .miniaturizable, .resizable],
            backing: .buffered,
            defer: false
        )
        window.title = "Excel 3D"
        window.minSize = NSSize(width: 920, height: 600)
        window.backgroundColor = NSColor(calibratedRed: 0.05, green: 0.07, blue: 0.09, alpha: 1.0)
        window.contentView = self.webView
        window.center()
        window.setFrameAutosaveName("Excel3DMainWindow")

        super.init(window: window)

        contentController.add(self, name: "nativeSaveFile")
        self.webView.uiDelegate = self
        self.webView.navigationDelegate = self

        if let url = URL(string: "excel3d://app/index.html") {
            self.webView.load(URLRequest(url: url))
        }
    }

    required init?(coder: NSCoder) {
        fatalError("init(coder:) has not been implemented")
    }

    func evalJS(_ script: String) {
        webView.evaluateJavaScript(script, completionHandler: nil)
    }

    // Native CSV Save Panel handler
    func userContentController(_ userContentController: WKUserContentController, didReceive message: WKScriptMessage) {
        guard message.name == "nativeSaveFile",
              let body = message.body as? [String: Any],
              let filename = body["filename"] as? String,
              let content = body["content"] as? String else { return }

        let panel = NSSavePanel()
        panel.title = "Export CSV from Excel 3D"
        panel.nameFieldStringValue = filename
        panel.allowedContentTypes = [.commaSeparatedText, .plainText]
        panel.canCreateDirectories = true

        if let win = self.window {
            panel.beginSheetModal(for: win) { response in
                if response == .OK, let dest = panel.url {
                    try? content.write(to: dest, atomically: true, encoding: .utf8)
                }
            }
        }
    }

    // Native CSV File Picker (Import CSV)
    func webView(_ webView: WKWebView,
                 runOpenPanelWith parameters: WKOpenPanelParameters,
                 initiatedByFrame frame: WKFrameInfo,
                 completionHandler: @escaping ([URL]?) -> Void) {
        let panel = NSOpenPanel()
        panel.title = "Import CSV into Excel 3D"
        panel.allowsMultipleSelection = parameters.allowsMultipleSelection
        panel.canChooseDirectories = false
        panel.canChooseFiles = true
        panel.allowedContentTypes = [.commaSeparatedText, .plainText, .tabSeparatedText]

        if let win = self.window {
            panel.beginSheetModal(for: win) { response in
                completionHandler(response == .OK ? panel.urls : nil)
            }
        } else {
            completionHandler(panel.runModal() == .OK ? panel.urls : nil)
        }
    }

    // Native JavaScript alert / confirm / prompt panels
    func webView(_ webView: WKWebView, runJavaScriptAlertPanelWithMessage message: String, initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping () -> Void) {
        let alert = NSAlert()
        alert.messageText = "Excel 3D"
        alert.informativeText = message
        alert.addButton(withTitle: "OK")
        if let win = self.window {
            alert.beginSheetModal(for: win) { _ in completionHandler() }
        } else {
            alert.runModal()
            completionHandler()
        }
    }

    func webView(_ webView: WKWebView, runJavaScriptConfirmPanelWithMessage message: String, initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping (Bool) -> Void) {
        let alert = NSAlert()
        alert.messageText = "Excel 3D"
        alert.informativeText = message
        alert.addButton(withTitle: "OK")
        alert.addButton(withTitle: "Cancel")
        if let win = self.window {
            alert.beginSheetModal(for: win) { resp in completionHandler(resp == .alertFirstButtonReturn) }
        } else {
            completionHandler(alert.runModal() == .alertFirstButtonReturn)
        }
    }

    func webView(_ webView: WKWebView, runJavaScriptTextInputPanelWithPrompt prompt: String, defaultText: String?, initiatedByFrame frame: WKFrameInfo, completionHandler: @escaping (String?) -> Void) {
        let alert = NSAlert()
        alert.messageText = prompt
        alert.addButton(withTitle: "OK")
        alert.addButton(withTitle: "Cancel")
        let input = NSTextField(frame: NSRect(x: 0, y: 0, width: 260, height: 24))
        input.stringValue = defaultText ?? ""
        alert.accessoryView = input
        if let win = self.window {
            alert.beginSheetModal(for: win) { resp in
                completionHandler(resp == .alertFirstButtonReturn ? input.stringValue : nil)
            }
            win.makeFirstResponder(input)
        } else {
            completionHandler(alert.runModal() == .alertFirstButtonReturn ? input.stringValue : nil)
        }
    }
}

// MARK: - App Delegate & Native macOS Menu Bar
final class AppDelegate: NSObject, NSApplicationDelegate {
    private var controllers: [Excel3DWindowController] = []
    private var webRoot: URL!

    func applicationDidFinishLaunching(_ notification: Notification) {
        guard let resURL = Bundle.main.resourceURL?.appendingPathComponent("web") else {
            NSApp.terminate(nil)
            return
        }
        self.webRoot = resURL
        buildMenuBar()
        openNewWindow()
        NSApp.activate(ignoringOtherApps: true)
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool {
        return true
    }

    private var activeController: Excel3DWindowController? {
        return NSApp.keyWindow?.windowController as? Excel3DWindowController ?? controllers.first
    }

    @objc func openNewWindow() {
        let wc = Excel3DWindowController(webRoot: webRoot)
        controllers.append(wc)
        wc.showWindow(nil)
    }

    @objc func triggerImportCSV() {
        activeController?.evalJS("document.getElementById('csvInput')?.click()")
    }

    @objc func triggerExportCSV() {
        activeController?.evalJS("document.getElementById('btnExportCsv')?.click()")
    }

    @objc func switchViewMode(_ sender: NSMenuItem) {
        guard let mode = sender.representedObject as? String else { return }
        activeController?.evalJS("document.querySelector('.mode-btn[data-mode=\"\(mode)\"]')?.click()")
    }

    @objc func resetIsoCamera() {
        activeController?.evalJS("document.querySelector('.cam-btn[data-cam=\"iso\"]')?.click()")
    }

    @objc func toggleAutoOrbit() {
        activeController?.evalJS("document.getElementById('btnOrbit')?.click()")
    }

    @objc func showShortcuts() {
        activeController?.evalJS("document.getElementById('btnShortcuts')?.click()")
    }

    @objc func reloadApp() {
        activeController?.webView.reload()
    }

    private func buildMenuBar() {
        let mainMenu = NSMenu()

        // App Menu
        let appItem = NSMenuItem()
        let appMenu = NSMenu()
        appMenu.addItem(withTitle: "About Excel 3D", action: #selector(NSApplication.orderFrontStandardAboutPanel(_:)), keyEquivalent: "")
        appMenu.addItem(NSMenuItem.separator())
        appMenu.addItem(withTitle: "Hide Excel 3D", action: #selector(NSApplication.hide(_:)), keyEquivalent: "h")
        appMenu.addItem(NSMenuItem.separator())
        appMenu.addItem(withTitle: "Quit Excel 3D", action: #selector(NSApplication.terminate(_:)), keyEquivalent: "q")
        appItem.submenu = appMenu
        mainMenu.addItem(appItem)

        // File Menu
        let fileItem = NSMenuItem()
        let fileMenu = NSMenu(title: "File")
        fileMenu.addItem(withTitle: "New Workbook Window", action: #selector(openNewWindow), keyEquivalent: "n")
        fileMenu.addItem(NSMenuItem.separator())
        fileMenu.addItem(withTitle: "Import CSV…", action: #selector(triggerImportCSV), keyEquivalent: "o")
        let exportItem = NSMenuItem(title: "Export CSV…", action: #selector(triggerExportCSV), keyEquivalent: "s")
        exportItem.keyEquivalentModifierMask = [.command, .shift]
        fileMenu.addItem(exportItem)
        fileMenu.addItem(NSMenuItem.separator())
        fileMenu.addItem(withTitle: "Close Window", action: #selector(NSWindow.performClose(_:)), keyEquivalent: "w")
        fileItem.submenu = fileMenu
        mainMenu.addItem(fileItem)

        // Edit Menu (enables native Cmd+C/V/X/Z/A in inputs)
        let editItem = NSMenuItem()
        let editMenu = NSMenu(title: "Edit")
        editMenu.addItem(withTitle: "Undo", action: Selector(("undo:")), keyEquivalent: "z")
        let redoItem = NSMenuItem(title: "Redo", action: Selector(("redo:")), keyEquivalent: "Z")
        editMenu.addItem(redoItem)
        editMenu.addItem(NSMenuItem.separator())
        editMenu.addItem(withTitle: "Cut", action: #selector(NSText.cut(_:)), keyEquivalent: "x")
        editMenu.addItem(withTitle: "Copy", action: #selector(NSText.copy(_:)), keyEquivalent: "c")
        editMenu.addItem(withTitle: "Paste", action: #selector(NSText.paste(_:)), keyEquivalent: "v")
        editMenu.addItem(withTitle: "Select All", action: #selector(NSText.selectAll(_:)), keyEquivalent: "a")
        editItem.submenu = editMenu
        mainMenu.addItem(editItem)

        // 3D View Menu
        let viewItem = NSMenuItem()
        let viewMenu = NSMenu(title: "3D View")
        let modes: [(String, String, String)] = [
            ("3D Pillars", "pillars", "1"),
            ("3D Surface", "surface", "2"),
            ("3D Stacked Sheets", "stacked", "3"),
            ("3D Data Cube", "cube", "4"),
            ("Flat 2D", "flat", "5")
        ]
        for (title, mode, key) in modes {
            let item = NSMenuItem(title: title, action: #selector(switchViewMode(_:)), keyEquivalent: key)
            item.representedObject = mode
            viewMenu.addItem(item)
        }
        viewMenu.addItem(NSMenuItem.separator())
        viewMenu.addItem(withTitle: "Reset Isometric View", action: #selector(resetIsoCamera), keyEquivalent: "0")
        viewMenu.addItem(withTitle: "Toggle Auto-Orbit", action: #selector(toggleAutoOrbit), keyEquivalent: "")
        viewMenu.addItem(NSMenuItem.separator())
        viewMenu.addItem(withTitle: "Windows Excel Shortcuts…", action: #selector(showShortcuts), keyEquivalent: "/")
        viewMenu.addItem(withTitle: "Reload Workbook", action: #selector(reloadApp), keyEquivalent: "r")
        viewMenu.addItem(NSMenuItem.separator())
        viewMenu.addItem(withTitle: "Enter Full Screen", action: #selector(NSWindow.toggleFullScreen(_:)), keyEquivalent: "f")
        viewItem.submenu = viewMenu
        mainMenu.addItem(viewItem)

        // Window Menu
        let winItem = NSMenuItem()
        let winMenu = NSMenu(title: "Window")
        winMenu.addItem(withTitle: "Minimize", action: #selector(NSWindow.performMiniaturize(_:)), keyEquivalent: "m")
        winMenu.addItem(withTitle: "Zoom", action: #selector(NSWindow.performZoom(_:)), keyEquivalent: "")
        winItem.submenu = winMenu
        mainMenu.addItem(winItem)

        NSApp.mainMenu = mainMenu
    }
}

let app = NSApplication.shared
app.setActivationPolicy(.regular)
let delegate = AppDelegate()
app.delegate = delegate
app.run()
