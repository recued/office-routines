import AppKit
import SwiftUI
import UniformTypeIdentifiers

@main
struct OfficeRoutinesApp {
    static func main() {
        switch Array(CommandLine.arguments.dropFirst()) {
        case []: break
        case ["--pick-xlsx"]: chooseFiles(.shared, folder: false); return
        case ["--pick-docx"]: chooseFiles(.shared, folder: false, extension: "docx"); return
        case ["--pick-pptx"]: chooseFiles(.shared, folder: false, extension: "pptx"); return
        case ["--pick-folder"]: chooseFiles(.shared, folder: true); return
        case ["--pick-source"]: chooseJobPath(.shared, types: excelTypes, directories: true); return
        case ["--pick-data"]: chooseJobPath(.shared, types: [.commaSeparatedText] + excelTypes); return
        case ["--pick-workbook"]: chooseJobPath(.shared, types: excelTypes); return
        case ["--pick-job"]: chooseJobPath(.shared, types: [.json]); return
        case ["--save-job-path"]: chooseJobPath(.shared, types: [.json], save: "OfficeRoutines Job.json"); return
        case ["--save-report-path"]: chooseJobPath(.shared, types: excelTypes, save: "Report.xlsx"); return
        case ["--save-review-path"]: chooseJobPath(.shared, types: [], save: "Amount review"); return
        case ["--save-review-list-path"]: chooseJobPath(.shared, types: [.commaSeparatedText], save: "Amount review.csv"); return
        case ["--save-document-output"]: chooseJobPath(.shared, types: [], save: "OfficeRoutines results"); return
        case ["--save-deck-path"]: chooseJobPath(.shared, types: [UTType(filenameExtension: "pptx")].compactMap { $0 }, save: "Presentation.pptx"); return
        default: exit(2)
        }
        let app = NSApplication.shared
        app.setActivationPolicy(.regular)
        let delegate = SetupWindow()
        app.delegate = delegate
        withExtendedLifetime(delegate) { app.run() }
    }

    static func chooseFiles(_ app: NSApplication, folder: Bool, extension suffix: String = "xlsx") {
        app.setActivationPolicy(.accessory)
        app.activate(ignoringOtherApps: true)
        let panel = NSOpenPanel()
        panel.canChooseFiles = !folder
        panel.canChooseDirectories = folder
        panel.allowsMultipleSelection = !folder
        panel.prompt = "Choose"
        panel.message = folder ? "Choose a parent folder for the results." : "Choose saved files for this recipe."
        if !folder, let type = UTType(filenameExtension: suffix) {
            panel.allowedContentTypes = [type]
        }
        let urls = panel.runModal() == .OK ? panel.urls : []
        printPaths(urls)
    }

    private static var excelTypes: [UTType] { [UTType(filenameExtension: "xlsx")].compactMap { $0 } }

    private static func chooseJobPath(_ app: NSApplication, types: [UTType], directories: Bool = false, save: String? = nil) {
        app.setActivationPolicy(.accessory)
        app.activate(ignoringOtherApps: true)
        if let save {
            let panel = NSSavePanel()
            panel.allowedContentTypes = types
            panel.nameFieldStringValue = save
            if types.isEmpty { panel.message = "Choose a new folder name for the verified results." }
            printPaths(panel.runModal() == .OK ? [panel.url].compactMap { $0 } : [])
        } else {
            let panel = NSOpenPanel()
            panel.canChooseDirectories = directories
            panel.canChooseFiles = true
            panel.allowedContentTypes = types
            printPaths(panel.runModal() == .OK ? panel.urls : [])
        }
    }

    private static func printPaths(_ urls: [URL]) {
        do {
            let paths = try JSONEncoder().encode(urls.map { $0.path })
            FileHandle.standardOutput.write(paths)
        } catch {
            exit(1)
        }
    }
}

private enum SetupAction: String {
    case start, stop, trust, status
    case install = "install-test-pane"
    case installWord = "install-word-pane"
    case installPowerPoint = "install-powerpoint-pane"
    case pair = "pairing-code"
    case forget = "forget-excel"

    var progress: String {
        switch self {
        case .start: "Starting the companion…"
        case .stop: "Stopping the companion…"
        case .trust: "Checking certificate trust…"
        case .status: "Checking setup…"
        case .install: "Installing the Excel test pane…"
        case .installWord: "Installing the Word test pane…"
        case .installPowerPoint: "Installing the PowerPoint test pane…"
        case .pair: "Getting the pairing code…"
        case .forget: "Clearing Excel enrollment…"
        }
    }
}

private struct SetupDiagnostics: Decodable {
    var companion: String?
    var officecli_version: String?
    var officecli_path: String?
    var errors: [String]?

    var officeCLI: String {
        if let officecli_version, !officecli_version.isEmpty {
            return officecli_version
        }
        return officecli_path == nil ? "Unavailable" : "Installed"
    }
}

private final class SetupState: ObservableObject {
    @Published var diagnostics: SetupDiagnostics?
    @Published var running: Bool?
    @Published var action: SetupAction?
    @Published var message = ""
    @Published var tone = WorkbookNoticeTone.info

    var companionStatus: String {
        if action == .status { return "Checking…" }
        guard let running else { return "Status unknown" }
        return running ? "Running" : "Unavailable"
    }
}

private struct SetupView: View {
    @ObservedObject var state: SetupState
    let version: String
    let perform: (SetupAction) -> Void
    let openJobs: () -> Void

    var body: some View {
        VStack(spacing: 0) {
            setupCards
            if let action = state.action {
                setupNotice(action.progress, working: true)
            } else if !state.message.isEmpty {
                setupNotice(state.message, tone: state.tone)
            }
        }
        .tint(workbookAccent)
        .frame(minWidth: 470, minHeight: 410)
    }

    private var setupCards: some View {
        ScrollView {
            VStack(alignment: .leading, spacing: 13) {
                HStack(alignment: .firstTextBaseline) {
                    Text("OfficeRoutines").font(.title2.weight(.semibold)).accessibilityAddTraits(.isHeader)
                    Spacer()
                    Text("Version \(version)").font(.caption).foregroundStyle(.secondary)
                }
                WorkbookCard {
                    HStack(spacing: 12) {
                        VStack(alignment: .leading, spacing: 4) {
                            Text("Workbook jobs").font(.headline)
                            Text("Prepare reports and review amounts from saved files.")
                                .font(.callout).foregroundStyle(.secondary)
                        }
                        Spacer()
                        Button("Open jobs…", action: openJobs)
                            .buttonStyle(.borderedProminent)
                            .keyboardShortcut("j", modifiers: .command)
                    }
                    Button("Open Office file…") { OfficeFile.choose() }
                }
                WorkbookCard {
                    HStack {
                        Text("Companion").font(.headline)
                        Spacer()
                        Label(state.companionStatus, systemImage: state.running == true ? "checkmark.circle.fill" : "circle")
                            .font(.caption.weight(.semibold))
                            .foregroundStyle(state.running == true ? Color(nsColor: .systemGreen) : .secondary)
                    }
                    HStack(alignment: .firstTextBaseline) {
                        Text("OfficeCLI")
                        Spacer()
                        Text(state.diagnostics?.officeCLI ?? "Checking…")
                            .foregroundStyle(.secondary)
                            .lineLimit(1)
                            .help(state.diagnostics?.officecli_path ?? "")
                    }
                    .font(.callout)
                    HStack {
                        if state.running == true {
                            Button("Stop companion") { perform(.stop) }
                        } else {
                            Button("Start companion") { perform(.start) }
                                .buttonStyle(.borderedProminent)
                        }
                        Spacer()
                        Button("Check setup") { perform(.status) }
                    }
                    .disabled(state.action != nil)
                    let errors = state.diagnostics?.errors ?? []
                    DisclosureGroup("Companion details") {
                        VStack(alignment: .leading, spacing: 8) {
                            if state.running == true {
                                Button("Apply companion settings") { perform(.start) }
                            } else {
                                Button("Stop companion") { perform(.stop) }
                            }
                            ForEach(errors, id: \.self) { error in
                                Text(error).font(.caption).foregroundStyle(.secondary)
                                    .fixedSize(horizontal: false, vertical: true)
                                    .textSelection(.enabled)
                            }
                        }
                        .frame(maxWidth: .infinity, alignment: .leading)
                        .padding(.top, 4)
                    }
                    .font(.callout)
                    .disabled(state.action != nil)
                }
                WorkbookCard(title: "Office add-ins") {
                    HStack {
                        Menu("Install test pane") {
                            Button("Excel") { perform(.install) }
                            Button("Word") { perform(.installWord) }
                            Button("PowerPoint") { perform(.installPowerPoint) }
                        }
                        Button("Copy pairing code") { perform(.pair) }
                    }
                    Text("After installation, reopen the Office app and connect from its OfficeRoutines pane.")
                        .font(.callout).foregroundStyle(.secondary)
                        .fixedSize(horizontal: false, vertical: true)
                    DisclosureGroup("Connection settings") {
                        HStack {
                            Button("Trust HTTPS certificate") { perform(.trust) }
                            Button("Forget Office enrollment…", role: .destructive) { perform(.forget) }
                        }
                        .padding(.top, 6)
                    }
                    .font(.callout)
                }
                .disabled(state.action != nil)
            }
            .padding(18)
        }
    }

    private func setupNotice(_ text: String, tone: WorkbookNoticeTone = .info, working: Bool = false) -> some View {
        VStack(spacing: 0) {
            Divider()
            WorkbookNotice(text: text, tone: tone, working: working, maxLines: 3)
                .padding(.horizontal, 18)
                .padding(.vertical, 10)
        }
        .background(.bar)
    }
}

final class SetupWindow: NSObject, NSApplicationDelegate {
    private var window: NSWindow!
    private var reportWindow: NSWindow?
    private var openJobsAtLaunch = false
    private let setup = SetupState()

    func applicationDidFinishLaunching(_ notification: Notification) {
        let version = Bundle.main.object(forInfoDictionaryKey: "OfficeRoutinesVersion") as? String ?? "Development"
        let view = SetupView(state: setup, version: version, perform: { [weak self] action in
            if action == .forget { self?.forgetExcel() }
            else { self?.run(action) }
        }, openJobs: { [weak self] in self?.showReportJobs() })
        window = NSWindow(contentViewController: NSHostingController(rootView: view))
        window.styleMask.insert([.closable, .miniaturizable, .resizable])
        window.title = "OfficeRoutines Setup"
        window.setContentSize(NSSize(width: 540, height: 488))
        window.center()
        if openJobsAtLaunch { showReportJobs() }
        else { window.makeKeyAndOrderFront(nil) }
        NSApp.activate(ignoringOtherApps: true)
        run(.status)
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool { true }

    func application(_ application: NSApplication, open urls: [URL]) {
        guard urls.contains(where: { $0.absoluteString == "officeroutines://jobs" }) else { return }
        if window == nil { openJobsAtLaunch = true }
        else { showReportJobs() }
    }

    private func showReportJobs() {
        if reportWindow == nil {
            let reports = NSWindow(contentViewController: NSHostingController(rootView: WorkbookJobsView()))
            reports.title = "OfficeRoutines Jobs"
            reports.styleMask.insert(.resizable)
            reports.setContentSize(NSSize(width: 800, height: 625))
            reports.isReleasedWhenClosed = false
            reports.center()
            reportWindow = reports
        }
        reportWindow?.deminiaturize(nil)
        reportWindow?.makeKeyAndOrderFront(nil)
        NSApp.activate(ignoringOtherApps: true)
    }

    private func forgetExcel() {
        let dialog = NSAlert()
        dialog.messageText = "Forget Office enrollment?"
        dialog.informativeText = "All open OfficeRoutines panes will disconnect. Use the new pairing code to enroll Office again."
        dialog.addButton(withTitle: "Forget Office")
        dialog.addButton(withTitle: "Cancel")
        if dialog.runModal() == .alertFirstButtonReturn { run(.forget) }
    }

    private func run(_ action: SetupAction) {
        guard setup.action == nil else { return }
        guard let script = Bundle.main.url(forResource: "companion", withExtension: "sh") else {
            setup.message = "The installed app is missing its companion setup script."
            setup.tone = .error
            return
        }
        setup.action = action
        setup.message = ""
        DispatchQueue.global(qos: .userInitiated).async {
            let process = Process()
            process.executableURL = URL(fileURLWithPath: "/bin/bash")
            process.arguments = [script.path, action.rawValue]
            let output = Pipe()
            process.standardOutput = output
            process.standardError = output
            do {
                try process.run()
                let data = output.fileHandleForReading.readDataToEndOfFile()
                process.waitUntilExit()
                let text = String(decoding: data, as: UTF8.self).trimmingCharacters(in: .whitespacesAndNewlines)
                DispatchQueue.main.async { self.show(action, text, success: process.terminationStatus == 0) }
            } catch {
                DispatchQueue.main.async { self.show(action, error.localizedDescription, success: false) }
            }
        }
    }

    private func show(_ action: SetupAction, _ output: String, success: Bool) {
        setup.action = nil
        setup.tone = success ? .success : .error
        guard success else {
            setup.message = output.isEmpty ? "Setup could not finish this action." : String(output.prefix(600))
            return
        }
        switch action {
        case .pair, .forget:
            NSPasteboard.general.clearContents()
            NSPasteboard.general.setString(output, forType: .string)
            setup.message = action == .pair ? "Pairing code copied. Paste it into the OfficeRoutines pane." :
                "Office enrollment cleared. The new pairing code is on the clipboard."
        case .status:
            if let info = try? JSONDecoder().decode(SetupDiagnostics.self, from: Data(output.utf8)) {
                setup.diagnostics = info
                setup.running = info.companion == "running"
            } else {
                setup.message = String(output.prefix(600))
                setup.tone = .info
            }
        case .start, .stop:
            setup.running = action == .start
            setup.message = String(output.prefix(600))
        case .trust:
            setup.message = String(output.prefix(600))
        case .install, .installWord, .installPowerPoint:
            setup.message = String(output.prefix(600))
        }
    }
}
