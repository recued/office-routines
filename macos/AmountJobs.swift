import AppKit
import SwiftUI
import UniformTypeIdentifiers

struct WorkbookJobsView: View {
    var body: some View {
        VStack(alignment: .leading, spacing: 8) {
            HStack(alignment: .firstTextBaseline) {
                Text("Workbook jobs").font(.title2.weight(.semibold)).accessibilityAddTraits(.isHeader)
                Spacer()
                Text("Runs with Excel closed").font(.callout).foregroundStyle(.secondary)
            }
            .padding(.horizontal, 18)
            .padding(.top, 13)
            TabView {
                ReportJobsView().tabItem { Text("Reports") }
                AmountJobsView().tabItem { Text("Compare amounts") }
            }
            .padding([.horizontal, .bottom], 10)
        }
        .tint(workbookAccent)
        .frame(minWidth: 700, minHeight: 535)
    }
}

private struct AmountSource: Codable, Equatable {
    var path = ""
    var sheet = ""
    var column = ""
    var first_row = 2
    var last_row: Int?

    var ready: Bool {
        !path.isEmpty && !sheet.isEmpty && !column.trimmingCharacters(in: .whitespaces).isEmpty && first_row > 0
    }
}

private struct AmountJob: Codable, Equatable {
    var version = 1
    var kind = "compare_amounts"
    var scale: Int? = 2
    var left = AmountSource()
    var right = AmountSource()
}

private struct AmountPreview: Decodable {
    struct Group: Decodable {
        let amount: String
        let left: Int
        let right: Int
    }

    let digest: String
    let differences: Int
    let groups: [Group]
    let left_rows: [Int]
    let right_rows: [Int]
}

private struct AmountReceipt: Decodable {
    let output: String
    let rows: Int
}

private final class AmountJobsState: ObservableObject {
    @Published var job = AmountJob()
    @Published var sheets: [[String]] = [[], []]
    @Published var preview: AmountPreview?
    @Published var result: URL?
    @Published var status = ""
    @Published var tone = WorkbookNoticeTone.info
    @Published var jobName: String?
    @Published var working = false
}

private struct AmountJobsView: View {
    @StateObject private var state = AmountJobsState()

    private var ready: Bool { state.job.left.ready && state.job.right.ready }

    var body: some View {
        VStack(spacing: 0) {
            WorkbookJobHeader(name: state.jobName, canSave: ready, new: newJob, open: openJob, save: saveJob)
                .padding(.horizontal, 17)
                .padding(.vertical, 10)
            Divider()
            ScrollViewReader { scroll in
                ScrollView {
                    VStack(alignment: .leading, spacing: 14) {
                        HStack(alignment: .top, spacing: 12) {
                            sourceEditor("First list", source: $state.job.left, index: 0)
                            sourceEditor("Second list", source: $state.job.right, index: 1)
                        }
                        DisclosureGroup("Review options") {
                            Stepper("Decimal places: \(state.job.scale ?? 2)", value: Binding(
                                get: { state.job.scale ?? 2 }, set: { state.job.scale = $0 }
                            ), in: 0...18)
                            .frame(width: 166)
                            .padding(.top, 5)
                        }
                        .font(.callout)
                        if let preview = state.preview {
                            reviewCard(preview).id("amount-preview")
                        }
                    }
                    .padding(18)
                }
                .onChange(of: state.preview != nil) { shown in
                    if shown {
                        scroll.scrollTo("amount-preview", anchor: .top)
                    }
                }
            }
            WorkbookActionBar(message: state.status, tone: state.tone, working: state.working, result: state.result) {
                if state.preview != nil {
                    Button("Compare again", action: compare).disabled(!ready)
                    Button("Save highlighted copies…", action: makeCopies)
                        .buttonStyle(.borderedProminent)
                        .keyboardShortcut(.defaultAction)
                } else {
                    Button("Compare amounts", action: compare)
                        .buttonStyle(.borderedProminent)
                        .keyboardShortcut(.defaultAction)
                        .disabled(!ready)
                }
            }
        }
        .disabled(state.working)
        .onChange(of: state.job) { _ in
            state.preview = nil
            state.result = nil
            if !state.working { state.status = "" }
        }
    }

    private func counted(_ count: Int, _ unit: String) -> String {
        "\(count) \(unit)\(count == 1 ? "" : "s")"
    }

    private func sourceEditor(_ title: String, source: Binding<AmountSource>, index: Int) -> some View {
        WorkbookCard(title: title) {
            WorkbookFileChoice(title: "Workbook", path: source.wrappedValue.path, placeholder: "Select an XLSX workbook",
                               pickerLabel: "Choose workbook for \(title.lowercased())") {
                selectSource(source, index: index)
            }
            if !source.wrappedValue.path.isEmpty {
                Divider()
                HStack(alignment: .top) {
                    sourceField("Worksheet") {
                        if state.sheets[index].isEmpty || !state.sheets[index].contains(source.wrappedValue.sheet) {
                            TextField("Worksheet", text: source.sheet)
                        } else {
                            Picker("Worksheet", selection: source.sheet) {
                                ForEach(state.sheets[index], id: \.self) { Text($0).tag($0) }
                            }
                            .labelsHidden()
                        }
                    }
                    sourceField("Amount column") {
                        TextField("Column letter", text: source.column, prompt: Text("D"))
                    }
                    .frame(width: 102)
                }
                DisclosureGroup("Row range") {
                    HStack(alignment: .top) {
                        sourceField("First row") {
                            TextField("First row", value: source.first_row, format: .number.grouping(.never))
                        }
                        sourceField("Last row") {
                            TextField("Last row", value: source.last_row, format: .number.grouping(.never), prompt: Text("End of sheet"))
                        }
                    }
                    .padding(.top, 5)
                }
                .font(.callout)
            }
        }
    }

    private func sourceField<Field: View>(_ title: String, @ViewBuilder field: () -> Field) -> some View {
        VStack(alignment: .leading, spacing: 4) {
            Text(title).font(.caption.weight(.semibold)).foregroundStyle(.secondary).accessibilityHidden(true)
            field()
        }
        .frame(maxWidth: .infinity, alignment: .leading)
    }

    private func reviewCard(_ preview: AmountPreview) -> some View {
        WorkbookCard(title: "Review") {
            if preview.differences == 0 {
                WorkbookNotice(text: "Amount counts agree.", tone: .success)
            } else {
                Text("\(counted(preview.differences, "amount group")) to review").font(.callout.weight(.semibold))
                Text("\(counted(preview.left_rows.count, "first-list cell")) · \(counted(preview.right_rows.count, "second-list cell"))")
                    .font(.caption).foregroundStyle(.secondary)
                Grid(alignment: .leading, horizontalSpacing: 18, verticalSpacing: 6) {
                    GridRow {
                        Text("Amount").frame(maxWidth: .infinity, alignment: .leading)
                        Text("First list").gridColumnAlignment(.trailing)
                        Text("Second list").gridColumnAlignment(.trailing)
                    }
                    .font(.caption.weight(.semibold))
                    .foregroundStyle(.secondary)
                    ForEach(preview.groups.indices, id: \.self) { index in
                        let group = preview.groups[index]
                        Divider().gridCellColumns(3)
                        GridRow {
                            Text(group.amount)
                            Text(group.left.formatted())
                            Text(group.right.formatted())
                        }
                        .font(.callout.monospacedDigit())
                    }
                }
                if preview.groups.count < preview.differences {
                    Text("Showing \(preview.groups.count) of \(preview.differences) groups.")
                        .font(.caption).foregroundStyle(.secondary)
                }
            }
        }
    }

    private func newJob() {
        state.job = AmountJob()
        state.jobName = nil
        state.sheets = [[], []]
        state.preview = nil
        state.result = nil
        state.status = ""
    }

    private func selectSource(_ source: Binding<AmountSource>, index: Int) {
        let panel = NSOpenPanel()
        panel.allowedContentTypes = [UTType(filenameExtension: "xlsx")].compactMap { $0 }
        guard panel.runModal() == .OK, let url = panel.url else { return }
        start(["job", "amounts", "inspect", url.path], activity: "Reading worksheets…") { (names: [String]) in
            state.sheets[index] = names
            source.wrappedValue.path = url.path
            if !names.contains(source.wrappedValue.sheet) { source.wrappedValue.sheet = names.first ?? "" }
        }
    }

    private func openJob() {
        let panel = NSOpenPanel()
        panel.allowedContentTypes = [.json]
        guard panel.runModal() == .OK, let url = panel.url else { return }
        do {
            var draft = try JSONDecoder().decode(AmountJob.self, from: Data(contentsOf: url))
            guard draft.version == 1, draft.kind == "compare_amounts" else {
                state.tone = .error
                state.status = "Choose an OfficeRoutines amount comparison."
                return
            }
            let directory = url.deletingLastPathComponent()
            draft.left.path = URL(fileURLWithPath: draft.left.path, relativeTo: directory).path
            draft.right.path = URL(fileURLWithPath: draft.right.path, relativeTo: directory).path
            state.job = draft
            state.jobName = url.lastPathComponent
            state.sheets = [[], []]
        } catch {
            state.tone = .error
            state.status = error.localizedDescription
        }
    }

    private func saveJob() {
        let panel = NSSavePanel()
        panel.allowedContentTypes = [.json]
        panel.nameFieldStringValue = "Compare amounts.json"
        guard panel.runModal() == .OK, let url = panel.url else { return }
        do {
            let encoder = JSONEncoder()
            encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
            try encoder.encode(state.job).write(to: url, options: .atomic)
            state.jobName = url.lastPathComponent
            state.tone = .success
            state.status = "Saved \(url.lastPathComponent)"
        } catch {
            state.tone = .error
            state.status = error.localizedDescription
        }
    }

    private func compare() {
        state.preview = nil
        state.result = nil
        start(["job", "amounts", "preview"], draft: state.job, activity: "Comparing amounts…") { (review: AmountPreview) in
            state.preview = review
        }
    }

    private func makeCopies() {
        guard let preview = state.preview else { return }
        let panel = NSSavePanel()
        panel.nameFieldStringValue = "Amount review"
        panel.message = "Choose a new folder name for the highlighted copies."
        guard panel.runModal() == .OK, let url = panel.url else { return }
        start(["job", "amounts", "copy", url.path, preview.digest], draft: state.job, activity: "Creating and verifying highlighted copies…") { (receipt: AmountReceipt) in
            state.result = URL(fileURLWithPath: receipt.output)
            state.tone = .success
            state.status = "Verified copies with \(counted(receipt.rows, "marked cell"))."
        }
    }

    private func start<T: Decodable>(
        _ args: [String], draft: AmountJob? = nil, activity: String, receive: @escaping (T) -> Void
    ) {
        state.working = true
        state.tone = .info
        state.status = activity
        DispatchQueue.global(qos: .userInitiated).async {
            let outcome = Result { try JSONDecoder().decode(T.self, from: runReportCommand(args, draft: draft)) }
            DispatchQueue.main.async {
                state.working = false
                state.status = ""
                switch outcome {
                case .success(let response): receive(response)
                case .failure(let error):
                    state.tone = .error
                    state.status = error.localizedDescription
                }
            }
        }
    }
}
