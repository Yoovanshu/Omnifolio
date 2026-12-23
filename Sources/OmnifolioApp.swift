import SwiftUI

@main
struct OmnifolioApp: App {
    @NSApplicationDelegateAdaptor(AppDelegate.self) private var appDelegate

    var body: some Scene {
        Window("Omnifolio", id: "main") {
            ContentView()
                .environmentObject(ConversionQueue.shared)
        }
        .windowResizability(.contentSize)
        .windowToolbarStyle(.unifiedCompact)
        .commands {
            CommandGroup(replacing: .newItem) {
                Button("Choose Files…") { AppDelegate.chooseFiles() }
                    .keyboardShortcut("o")
            }
            CommandGroup(after: .appInfo) {
                Button("Test Conversion Engine…") { AppDelegate.runSelfTest() }
                Menu("Licenses") {
                    Button("Omnifolio") { AppDelegate.openResource("LICENSE.txt") }
                    Button("Third-Party Notices") { AppDelegate.openResource("THIRD-PARTY-NOTICES.txt") }
                    Button("LibreOffice and Its Components") {
                        AppDelegate.openResource("LibreOffice.app/Contents/Resources/LICENSE.html")
                    }
                }
            }
        }
    }
}

final class AppDelegate: NSObject, NSApplicationDelegate {
    func applicationWillFinishLaunching(_ notification: Notification) {
        ConversionEngine.cleanWorkDir()
    }

    /// Warm the engine now, so the first file doesn't wait for LibreOffice to start.
    func applicationDidFinishLaunching(_ notification: Notification) {
        // macOS prepares text recognition once for every newly installed app, which takes about a minute.
        // Starting now means it's usually over before the first photo; documents wait only if they have picture-only pages.
        Task(priority: .utility) { await TextRecognizer.warmUp() }
        Task(priority: .utility) {
            await ConversionEngine.shared.prewarm()
            // The rest can wait until the app has been open for a moment: a first Word file must not queue behind it.
            try? await Task.sleep(for: .seconds(3))
            await ConversionEngine.shared.warmPowerPoint()
        }
    }

    func applicationWillTerminate(_ notification: Notification) {
        EngineServer.killRunning()
    }

    /// Keep running (windowless) to finish a batch; the queue quits the app when it's done.
    @MainActor
    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool {
        let queue = ConversionQueue.shared
        if queue.isWorking { queue.quitWhenDone = true; return false }
        return true
    }

    /// Files dropped on the Dock icon or sent via "Open With".
    func application(_ application: NSApplication, open urls: [URL]) {
        Task { @MainActor in ConversionQueue.shared.enqueue(urls) }
    }

    @MainActor
    static func openResource(_ path: String) {
        guard let resources = Bundle.main.resourceURL else { return }
        NSWorkspace.shared.open(resources.appendingPathComponent(path))
    }

    @MainActor
    static func runSelfTest() {
        Task {
            let result = await ConversionEngine.shared.selfTest()
            let alert = NSAlert()
            alert.messageText = result.ok ? "The conversion engine works" : "The conversion engine isn’t working"
            alert.informativeText = result.message
            alert.alertStyle = result.ok ? .informational : .warning
            alert.addButton(withTitle: "OK")
            if !result.ok { alert.addButton(withTitle: "Show Log") }
            if alert.runModal() == .alertSecondButtonReturn {
                NSWorkspace.shared.activateFileViewerSelecting([EnginePaths.logFile])
            }
        }
    }

    @MainActor
    static func chooseFiles() {
        let panel = NSOpenPanel()
        panel.allowsMultipleSelection = true
        panel.canChooseDirectories = false
        panel.allowedContentTypes = FileKind.contentTypes
        panel.prompt = ConversionQueue.shared.isMerging ? "Add" : "Convert"
        if panel.runModal() == .OK { ConversionQueue.shared.enqueue(panel.urls) }
    }
}
