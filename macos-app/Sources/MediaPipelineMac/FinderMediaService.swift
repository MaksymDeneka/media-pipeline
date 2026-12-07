import AppKit
import SwiftUI

@MainActor
final class FinderMediaService: NSObject {
    private var batch: Task<Void, Never>?
    private var worker: WorkerClient?
    private var isShuttingDown = false

    @objc(cleanMedia:userData:error:)
    func cleanMedia(
        _ pasteboard: NSPasteboard,
        userData: String?,
        error: AutoreleasingUnsafeMutablePointer<NSString?>?
    ) {
        guard batch == nil, !isShuttingDown else {
            error?.pointee = "Media Pipeline is busy."
            return
        }
        let urls = pasteboard.readObjects(forClasses: [NSURL.self], options: [.urlReadingFileURLsOnly: true])
            as? [URL] ?? []
        guard !urls.isEmpty else {
            error?.pointee = "Select a folder or media files in Finder."
            return
        }

        let paths = urls.map(\.path)
        batch = Task {
            defer { batch = nil }
            await clean(paths: paths)
        }
    }

    func shutdown() async {
        isShuttingDown = true
        await worker?.shutdown()
    }

    private func clean(paths: [String]) async {
        do {
            let appPaths = try AppPaths.current()
            if !FileManager.default.fileExists(atPath: appPaths.configFile.path) {
                try ConfigurationStore(configURL: appPaths.configFile).load()
            }
            let worker = WorkerClient(configURL: appPaths.configFile, executableURL: AppPaths.workerExecutable())
            self.worker = worker
            defer { self.worker = nil }

            let plan = try await worker.planMediaCleaning(selection: paths)
            guard !isShuttingDown else { return }
            if #available(macOS 14, *) {
                NSApp.activate()
            } else {
                NSApp.activate(ignoringOtherApps: true)
            }
            guard !plan.files.isEmpty else {
                showResult(
                    title: "No supported media found",
                    message: "Select images, videos, or a folder containing them.",
                    failures: plan.failures
                )
                return
            }

            let count = plan.files.count
            let confirmation = NSAlert()
            confirmation.messageText = count == 1 ? "Clean 1 media file in place?" : "Clean \(count) media files in place?"
            confirmation.informativeText = """
                Cleaned files stay in the same folders. Some extensions can change, such as MOV to MP4.
                Originals go in a Media Pipeline Originals folder next to the cleaned files.
                """
            confirmation.addButton(withTitle: "Clean")
            confirmation.addButton(withTitle: "Cancel")
            guard confirmation.runModal() == .alertFirstButtonReturn, !isShuttingDown else { return }

            let progress = NSPanel(
                contentRect: NSRect(x: 0, y: 0, width: 340, height: 100),
                styleMask: [.titled, .closable],
                backing: .buffered,
                defer: false
            )
            progress.title = "Clean Media in Place"
            progress.isReleasedWhenClosed = false
            progress.contentViewController = NSHostingController(rootView:
                ProgressView(count == 1 ? "Cleaning 1 media file…" : "Cleaning \(count) media files…")
                    .progressViewStyle(.linear)
                    .padding(24)
                    .frame(width: 340)
            )
            progress.center()
            progress.makeKeyAndOrderFront(nil)
            defer { progress.close() }

            let result = try await worker.cleanMedia(files: plan.files)
            progress.orderOut(nil)
            guard !isShuttingDown else { return }
            let originals = result.originalFolders.count == 1 ? result.originalFolders.first : nil
            let failures = plan.failures + result.failures
            showResult(
                title: failures.isEmpty ? "Media cleaned" : "Media cleaning finished with issues",
                message: "Cleaned \(result.cleaned) of \(count) \(count == 1 ? "file" : "files").",
                failures: failures,
                showOriginals: originals
            )
        } catch {
            guard !isShuttingDown else { return }
            showResult(title: "Media cleaning stopped", message: error.localizedDescription)
        }
    }

    private func showResult(
        title: String,
        message: String,
        failures: [FinderMediaFailure] = [],
        showOriginals: String? = nil
    ) {
        let alert = NSAlert()
        alert.messageText = title
        alert.informativeText = message
        if !failures.isEmpty {
            let scroll = NSTextView.scrollableTextView()
            scroll.frame = NSRect(x: 0, y: 0, width: 400, height: min(180, 55 * failures.count))
            if let details = scroll.documentView as? NSTextView {
                details.isEditable = false
                details.string = failures.map {
                    ($0.path as NSString).abbreviatingWithTildeInPath + "\n" + $0.error
                }.joined(separator: "\n\n")
            }
            alert.accessoryView = scroll
        }
        alert.addButton(withTitle: "OK")
        if showOriginals != nil { alert.addButton(withTitle: "Show Originals") }
        if alert.runModal() == .alertSecondButtonReturn, let showOriginals {
            NSWorkspace.shared.open(URL(fileURLWithPath: showOriginals, isDirectory: true))
        }
    }
}
