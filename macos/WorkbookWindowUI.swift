import AppKit
import SwiftUI
import UniformTypeIdentifiers

let workbookAccent = Color(red: 0.07, green: 0.39, blue: 0.33)

enum OfficeFile: String, CaseIterable {
    case xlsx, docx, pptx

    var app: String {
        switch self {
        case .xlsx: "Excel"
        case .docx: "Word"
        case .pptx: "PowerPoint"
        }
    }

    private var bundleID: String {
        self == .pptx ? "com.microsoft.Powerpoint" : "com.microsoft.\(app)"
    }

    @MainActor static func choose(in directory: URL? = nil) {
        let panel = NSOpenPanel()
        panel.prompt = "Open in Office"
        panel.directoryURL = directory
        panel.allowedContentTypes = allCases.compactMap { UTType(filenameExtension: $0.rawValue) }
        if panel.runModal() == .OK, let url = panel.url,
           let format = Self(rawValue: url.pathExtension.lowercased()) {
            format.open(url)
        }
    }

    @MainActor func open(_ file: URL) {
        guard (try? file.resourceValues(forKeys: [.isRegularFileKey]).isRegularFile) == true else {
            Self.showError("The selected Office file is unavailable.")
            return
        }
        let workspace = NSWorkspace.shared
        guard let application = workspace.urlForApplication(withBundleIdentifier: bundleID) else {
            Self.showError("Microsoft \(app) is unavailable on this Mac.")
            return
        }
        workspace.open([file], withApplicationAt: application, configuration: NSWorkspace.OpenConfiguration()) { _, error in
            if let error {
                DispatchQueue.main.async { Self.showError(error.localizedDescription) }
            }
        }
    }

    @MainActor private static func showError(_ message: String) {
        let alert = NSAlert()
        alert.messageText = "Could not open the Office file"
        alert.informativeText = message
        if let window = NSApp.keyWindow { alert.beginSheetModal(for: window) }
        else { alert.runModal() }
    }
}

struct OpenOfficeButton: View {
    let file: URL
    var allowsResultDirectory = false

    var body: some View {
        if let format = OfficeFile(rawValue: file.pathExtension.lowercased()) {
            Button("Open in \(format.app)") { format.open(file) }
        } else if allowsResultDirectory, (try? file.resourceValues(forKeys: [.isDirectoryKey]).isDirectory) == true {
            Button("Open result…") { OfficeFile.choose(in: file) }
        }
    }
}

struct WorkbookCard<Content: View>: View {
    var title: String? = nil
    @ViewBuilder var content: Content

    var body: some View {
        VStack(alignment: .leading, spacing: 10) {
            if let title { Text(title).font(.headline).accessibilityAddTraits(.isHeader) }
            content
        }
        .frame(maxWidth: .infinity, alignment: .leading)
        .padding(14)
        .background(Color(nsColor: .controlBackgroundColor), in: RoundedRectangle(cornerRadius: 9))
        .overlay {
            RoundedRectangle(cornerRadius: 9).strokeBorder(Color(nsColor: .separatorColor).opacity(0.44))
                .allowsHitTesting(false)
        }
    }
}

struct WorkbookFileChoice: View {
    let title: String
    let path: String
    let placeholder: String
    var symbol = "tablecells"
    var pickerLabel: String? = nil
    let action: () -> Void

    var body: some View {
        HStack(spacing: 10) {
            Image(systemName: symbol)
                .font(.system(size: 17))
                .foregroundStyle(.secondary)
                .frame(width: 25)
                .accessibilityHidden(true)
            VStack(alignment: .leading, spacing: 2) {
                Text(title).font(.caption.weight(.semibold)).foregroundStyle(.secondary)
                Text(path.isEmpty ? placeholder : URL(fileURLWithPath: path).lastPathComponent)
                    .foregroundStyle(path.isEmpty ? .secondary : .primary)
                    .lineLimit(1)
                    .truncationMode(.middle)
                    .help(path.isEmpty ? placeholder : path)
            }
            Spacer(minLength: 4)
            if !path.isEmpty { OpenOfficeButton(file: URL(fileURLWithPath: path)) }
            Button(path.isEmpty ? "Choose…" : "Change…", action: action)
                .accessibilityLabel(pickerLabel ?? "Choose \(title.lowercased())")
        }
    }
}

struct WorkbookJobHeader: View {
    var name: String?
    var canSave: Bool
    let new: () -> Void
    let open: () -> Void
    let save: () -> Void

    var body: some View {
        HStack(spacing: 8) {
            Text(name ?? "Unsaved job")
                .font(.callout.weight(.semibold))
                .lineLimit(1)
                .truncationMode(.middle)
                .help(name ?? "Unsaved job")
            Spacer()
            Button("New job", action: new)
            Button("Open saved job…", action: open)
                .keyboardShortcut("o", modifiers: .command)
            Button("Save job…", action: save)
                .keyboardShortcut("s", modifiers: .command)
                .disabled(!canSave)
        }
    }
}

enum WorkbookNoticeTone {
    case info, success, error

    var symbol: String {
        switch self {
        case .info: "info.circle"
        case .success: "checkmark.circle.fill"
        case .error: "exclamationmark.circle.fill"
        }
    }

    var color: Color {
        switch self {
        case .info: .secondary
        case .success: Color(nsColor: .systemGreen)
        case .error: Color(nsColor: .systemRed)
        }
    }
}

struct WorkbookNotice: View {
    let text: String
    var tone: WorkbookNoticeTone = .info
    var working = false
    var maxLines: Int? = nil

    var body: some View {
        HStack(alignment: .firstTextBaseline, spacing: 7) {
            if working {
                ProgressView().controlSize(.small).accessibilityHidden(true)
            } else {
                Image(systemName: tone.symbol).foregroundStyle(tone.color).accessibilityHidden(true)
            }
            Text(text)
                .font(.callout)
                .lineLimit(maxLines)
                .fixedSize(horizontal: false, vertical: true)
                .help(text)
                .contextMenu {
                    Button("Copy message") {
                        NSPasteboard.general.clearContents()
                        NSPasteboard.general.setString(text, forType: .string)
                    }
                }
        }
        .frame(maxWidth: .infinity, alignment: .leading)
    }
}

struct WorkbookActionBar<Actions: View>: View {
    let message: String
    var tone: WorkbookNoticeTone = .info
    var working = false
    var result: URL?
    @ViewBuilder var actions: Actions

    var body: some View {
        VStack(spacing: 7) {
            Divider()
            VStack(alignment: .leading, spacing: 8) {
                if !message.isEmpty { WorkbookNotice(text: message, tone: tone, working: working, maxLines: 3) }
                if let result {
                    HStack(spacing: 8) {
                        Text(result.lastPathComponent)
                            .font(.callout.weight(.semibold))
                            .lineLimit(1)
                            .truncationMode(.middle)
                            .help(result.path)
                        Spacer(minLength: 6)
                        OpenOfficeButton(file: result, allowsResultDirectory: true)
                        Button("Show in Finder") { NSWorkspace.shared.activateFileViewerSelecting([result]) }
                    }
                }
                HStack {
                    Spacer()
                    actions
                }
            }
            .padding(.horizontal, 16)
            .padding(.vertical, 9)
        }
        .background(.bar)
    }
}
