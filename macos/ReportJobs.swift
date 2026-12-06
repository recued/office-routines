import AppKit
import SwiftUI
import UniformTypeIdentifiers

private enum ReportMode: String, Codable, CaseIterable {
    case refresh, template, fill

    var title: String {
        switch self {
        case .refresh: "Refresh report"
        case .template: "Update template rows"
        case .fill: "Fill template from data"
        }
    }
    var workbookLabel: String { self == .refresh ? "Working report" : "Master template" }
}

private enum ReportType: String, Codable, CaseIterable {
    case text, integer, decimal, date, boolean

    var title: String {
        switch self {
        case .text: "Text"
        case .integer: "Whole number"
        case .decimal: "Decimal"
        case .date: "Date (YYYY-MM-DD)"
        case .boolean: "True or false"
        }
    }
}

private struct ReportMapping: Codable, Equatable {
    var source = ""
    var target = ""
    var type: ReportType = .text
    var scale: Int? = nil
}

private struct ReportWorkbookInput: Codable, Hashable {
    let sheet: String?
    let table: String?
}

private struct ReportJob: Codable, Equatable {
    private struct TemplateField: Decodable {
        let name: String?
    }

    var version = 1
    var kind = "table_report"
    var mode: ReportMode = .refresh
    var base = ""
    var inputs = ""
    var workbook_input: ReportWorkbookInput?
    var table = ""
    var key: ReportMapping?
    var values: [ReportMapping] = []

    private enum CodingKeys: String, CodingKey {
        case version, kind, mode, base, inputs, workbook_input, table, key, values
    }
    private enum TemplateKeys: String, CodingKey { case fields }

    init() {}

    init(from decoder: Decoder) throws {
        let template = try decoder.container(keyedBy: TemplateKeys.self)
        if let mappings = try template.decodeIfPresent([TemplateField].self, forKey: .fields), !mappings.isEmpty {
            throw ReportCommandError("Open this field mapping job from the OfficeRoutines pane in Excel, or run it with ofrt job run.")
        }
        let fields = try decoder.container(keyedBy: CodingKeys.self)
        version = try fields.decode(Int.self, forKey: .version)
        kind = try fields.decode(String.self, forKey: .kind)
        mode = try fields.decode(ReportMode.self, forKey: .mode)
        base = try fields.decode(String.self, forKey: .base)
        inputs = try fields.decode(String.self, forKey: .inputs)
        workbook_input = try fields.decodeIfPresent(ReportWorkbookInput.self, forKey: .workbook_input)
        table = try fields.decode(String.self, forKey: .table)
        values = try fields.decode([ReportMapping].self, forKey: .values)
        // Fill jobs ignore the match key. Older pane jobs saved an empty key
        // with no value type, which is invalid only for keyed report updates.
        if mode != .fill {
            key = try fields.decodeIfPresent(ReportMapping.self, forKey: .key)
        }
    }


    var keyMapping: ReportMapping {
        get { key ?? ReportMapping() }
        set { key = newValue }
    }
}

private struct ReportInputs: Decodable {
    struct Table: Decodable {
        let name: String
        let sheet: String
        let columns: [String]
        let calculated: [String]?
    }

    struct SourceChoice: Decodable {
        let title: String
        let selection: ReportWorkbookInput
    }

    let headers: [String]
    let tables: [Table]
    let source_choices: [SourceChoice]?
    let source_issue: String?
}

private struct ReportPreview: Decodable {
    struct Row: Decodable {
        let file: String
        let sheet: String?
        let row: Int
    }

    struct Change: Decodable {
        let source: Row
        let sheet: String
        let cell: String
        let before: String
        let after: String
    }

    let input_rows: Int
    let matched_rows: Int
    let changed_cells: Int
    let changes: [Change]
    let unmatched: [Row]
    let previous_rows: Int?
    let result_rows: Int?
}

private struct ReportReceipt: Decodable {
    let output: String
    let rows: Int
}

private final class ReportJobsState: ObservableObject {
    @Published var job = ReportJob()
    @Published var metadata: ReportInputs?
    @Published var preview: (plan: ReportPreview, id: UUID)?
    @Published var result: URL?
    @Published var isWorking = false
    @Published var status = ""
    @Published var tone = WorkbookNoticeTone.info
    @Published var jobName: String?
}

struct ReportJobsView: View {
    @StateObject private var state = ReportJobsState()

    private var table: ReportInputs.Table? {
        state.metadata?.tables.first { $0.name == state.job.table }
    }

    private var prepared: ReportJob {
        var result = state.job
        if result.mode == .fill { result.key = nil }
        result.values = result.values.filter { $0.target != result.key?.target && !$0.source.isEmpty }
        return result
    }

    private var mappingIsReady: Bool {
        let job = prepared
        guard let metadata = state.metadata, let table, !job.values.isEmpty else { return false }
        let mappings = job.mode == .fill ? job.values : [job.keyMapping] + job.values
        return mappings.allSatisfy {
            table.columns.contains($0.target) && metadata.headers.contains($0.source) &&
            (job.mode != .fill || table.calculated?.contains($0.target) != true)
        }
    }

    var body: some View {
        VStack(spacing: 0) {
            WorkbookJobHeader(name: state.jobName, canSave: mappingIsReady, new: newJob, open: openJob, save: saveJob)
                .padding(.horizontal, 17)
                .padding(.vertical, 10)
            Divider()
            ScrollViewReader { scroll in
                ScrollView {
                    VStack(alignment: .leading, spacing: 14) {
                        WorkbookCard(title: "Report type") {
                            Picker("Report type", selection: $state.job.mode) {
                                ForEach(ReportMode.allCases, id: \.self) { Text($0.title).tag($0) }
                            }
                            .pickerStyle(.segmented)
                            .labelsHidden()
                        }
                        reportFiles
                        if let metadata = state.metadata {
                            WorkbookCard(title: "Column mapping") { mappingForm(metadata) }
                        }
                        if let preview = state.preview {
                            WorkbookCard(title: "Preview") {
                                previewForm(preview.plan).id(preview.id)
                            }
                            .id("preview")
                        }
                    }
                    .padding(20)
                }
                .onChange(of: state.preview != nil) { shown in
                    if shown { scroll.scrollTo("preview", anchor: .top) }
                }
            }
            WorkbookActionBar(message: state.status, tone: state.tone, working: state.isWorking, result: state.result) {
                Button("Preview", action: previewJob).disabled(!mappingIsReady)
                Button("Create verified copy…", action: runJob).disabled(!mappingIsReady)
                    .buttonStyle(.borderedProminent)
                    .keyboardShortcut(.defaultAction)
            }
        }
        .disabled(state.isWorking)
        .frame(minWidth: 640, minHeight: 495)
        .onChange(of: state.job) { _ in
            state.preview = nil
            state.result = nil
            if !state.isWorking { state.status = "" }
        }
    }

    private func newJob() {
        state.job = ReportJob()
        state.jobName = nil
        state.metadata = nil
        state.preview = nil
        state.result = nil
        state.status = ""
    }

    private var reportFiles: some View {
        WorkbookCard {
            WorkbookFileChoice(title: state.job.mode.workbookLabel, path: state.job.base, placeholder: "Select an XLSX workbook") {
                if let file = choose(type: UTType(filenameExtension: "xlsx")) {
                    state.job.base = file.path
                    inspect()
                }
            }
            Divider()
            WorkbookFileChoice(title: "Data source", path: state.job.inputs, placeholder: "Select an XLSX workbook or CSV folder", symbol: "tray") {
                if let source = choose(type: UTType(filenameExtension: "xlsx"), allowDirectories: true) {
                    state.job.inputs = source.path
                    if (try? source.resourceValues(forKeys: [.isDirectoryKey]).isDirectory) == true {
                        state.job.workbook_input = nil
                    }
                    inspect()
                }
            }
            if let metadata = state.metadata, let choices = metadata.source_choices {
                workbookSourcePicker(choices)
                if let message = metadata.source_issue {
                    WorkbookNotice(text: message, tone: .error)
                }
            }
        }
    }

    private func workbookSourcePicker(_ choices: [ReportInputs.SourceChoice]) -> some View {
        let selection = Binding(
            get: { state.job.workbook_input },
            set: { chosen in
                guard chosen != state.job.workbook_input else { return }
                state.job.workbook_input = chosen
                inspect()
            }
        )
        return Picker("Source sheet or table", selection: selection) {
            Text("Select a worksheet or named table").tag(nil as ReportWorkbookInput?)
            if let current = state.job.workbook_input, !choices.contains(where: { $0.selection == current }) {
                Text(current.table ?? current.sheet ?? "Selected source").tag(Optional(current))
            }
            ForEach(choices, id: \.selection) { option in
                Text(option.title).tag(Optional(option.selection))
            }
        }
    }

    private func mappingForm(_ metadata: ReportInputs) -> some View {
        let job = state.job
        let filling = job.mode == .fill
        let columns = table?.columns ?? []
        return VStack(alignment: .leading, spacing: 10) {
            Picker("Target table", selection: $state.job.table) {
                if !metadata.tables.contains(where: { $0.name == job.table }) {
                    Text(job.table.isEmpty ? "Choose a table" : "\(job.table) (missing)").tag(job.table)
                }
                ForEach(metadata.tables, id: \.name) { table in
                    Text("\(table.name) · \(table.sheet)").tag(table.name)
                }
            }
            if !filling && !metadata.headers.isEmpty {
                Divider()
                Picker("Match rows by", selection: $state.job.keyMapping.target) {
                    if !columns.contains(job.keyMapping.target) {
                        Text(job.keyMapping.target.isEmpty ? "Choose a report column" :
                             "\(job.keyMapping.target) (missing)").tag(job.keyMapping.target)
                    }
                    ForEach(columns, id: \.self) { Text($0).tag($0) }
                }
                mappingRow("Source key", mapping: $state.job.keyMapping, headers: metadata.headers,
                           empty: "Choose a source column")
            }
            if metadata.headers.isEmpty {
                if metadata.source_issue == nil {
                    Text("Choose a source worksheet or table to map its columns.")
                        .font(.callout).foregroundStyle(.secondary)
                }
            } else {
                columnMappings(filling: filling, columns: columns, headers: metadata.headers)
            }
        }
    }

    private func columnMappings(filling: Bool, columns: [String], headers: [String]) -> some View {
        let job = state.job
        return VStack(alignment: .leading, spacing: 7) {
            Divider()
            Text(filling ? "Columns to fill" : "Columns to update").font(.subheadline.weight(.semibold))
            let missing = job.values.map(\.target).filter { !columns.contains($0) }
            ForEach((columns + missing).filter { filling || $0 != job.keyMapping.target }, id: \.self) { target in
                let mapping = Binding(
                    get: { state.job.values.first { $0.target == target } ?? ReportMapping(target: target) },
                    set: { value in
                        state.job.values.removeAll { $0.target == target }
                        if !value.source.isEmpty {
                            state.job.values.append(value)
                        }
                    }
                )
                if filling && table?.calculated?.contains(target) == true {
                    HStack {
                        Text(target).frame(width: 160, alignment: .leading)
                        Text("Calculated column").foregroundStyle(.secondary)
                        if !mapping.wrappedValue.source.isEmpty {
                            Button("Clear mapping") { state.job.values.removeAll { $0.target == target } }
                        }
                    }
                } else {
                    mappingRow(columns.contains(target) ? target : "\(target) (missing)", mapping: mapping,
                               headers: headers, empty: filling ? "Leave blank" : "Leave as is")
                }
            }
            Text(filling ? "Each input record becomes one row. Template sample values are replaced." :
                 "Blank input values clear mapped cells. Choose Text for keys with leading zeros.")
                .font(.callout).foregroundStyle(.secondary)
        }
    }

    private func mappingRow(_ title: String, mapping: Binding<ReportMapping>, headers: [String], empty: String) -> some View {
        HStack {
            Text(title).font(.callout.weight(.medium))
                .lineLimit(1).help(title).frame(width: 160, alignment: .leading)
            Picker("Source column for \(title)", selection: mapping.source) {
                Text(empty).tag("")
                let selected = mapping.wrappedValue.source
                if !selected.isEmpty && !headers.contains(selected) {
                    Text("\(selected) (missing)").tag(selected)
                }
                ForEach(headers, id: \.self) { Text($0).tag($0) }
            }
            .frame(maxWidth: .infinity)
            Picker("Value type for \(title)", selection: Binding(
                get: { mapping.wrappedValue.type },
                set: {
                    var value = mapping.wrappedValue
                    value.type = $0
                    value.scale = $0 == .decimal ? 2 : nil
                    mapping.wrappedValue = value
                }
            )) {
                ForEach(ReportType.allCases, id: \.self) { Text($0.title).tag($0) }
            }
            .frame(width: 165)
            .disabled(mapping.wrappedValue.source.isEmpty)
            if mapping.wrappedValue.type == .decimal {
                Stepper("\(mapping.wrappedValue.scale ?? 0) places", value: Binding(
                    get: { mapping.wrappedValue.scale ?? 0 },
                    set: { mapping.scale.wrappedValue = $0 }
                ), in: 0...18)
                .frame(width: 95)
            }
        }
        .labelsHidden()
    }

    private func previewForm(_ preview: ReportPreview) -> some View {
        LazyVStack(alignment: .leading, spacing: 7) {
            if let rows = preview.result_rows, let previous = preview.previous_rows {
                Text("\(previous) template rows → \(rows) filled rows · \(preview.changed_cells) mapped cells")
                    .font(.callout.weight(.semibold))
            } else {
                Text("\(preview.matched_rows) of \(preview.input_rows) rows matched · \(preview.changed_cells) cells would change")
                    .font(.callout.weight(.semibold))
            }
            if !preview.unmatched.isEmpty {
                WorkbookNotice(text: "Resolve \(preview.unmatched.count) unmatched source rows before running.", tone: .error)
                ForEach(preview.unmatched.indices, id: \.self) { sourceLink(preview.unmatched[$0]) }
            }
            if !preview.changes.isEmpty {
                HStack {
                    Text("Cell").frame(width: 142, alignment: .leading)
                    Text("Proposed value").frame(maxWidth: .infinity, alignment: .leading)
                    Text("Source record").frame(width: 220, alignment: .leading)
                }
                .font(.caption.weight(.semibold))
                .foregroundStyle(.secondary)
                .padding(.top, 4)
            }
            ForEach(preview.changes.indices, id: \.self) { index in
                let change = preview.changes[index]
                Divider()
                HStack(alignment: .firstTextBaseline) {
                    Text("\(change.sheet)!\(change.cell)")
                        .font(.system(.callout, design: .monospaced))
                        .frame(width: 142, alignment: .leading)
                    Text(preview.result_rows == nil ? "\(display(change.before)) → \(display(change.after))" :
                         display(change.after))
                        .lineLimit(2)
                        .frame(maxWidth: .infinity, alignment: .leading)
                        .textSelection(.enabled)
                    sourceLink(change.source)
                        .frame(width: 220, alignment: .leading)
                }
                .font(.callout)
            }
            if preview.changes.count < preview.changed_cells {
                Text("Showing \(preview.changes.count) of \(preview.changed_cells) changes.")
                    .font(.caption).foregroundStyle(.secondary)
            }
        }
    }

    private func display(_ value: String) -> String {
        value.isEmpty ? "(blank)" : String(value.prefix(256))
    }

    private func sourceLink(_ row: ReportPreview.Row) -> some View {
        let file = URL(fileURLWithPath: row.file)
        let location = row.sheet.map { "\($0) · row \(row.row)" } ?? "row \(row.row)"
        let title = "\(file.lastPathComponent) · \(location)"
        return Button {
            NSWorkspace.shared.open(file)
        } label: {
            Text(title).lineLimit(1)
        }
        .buttonStyle(.link)
        .help("\(file.path) · \(location)")
    }

    private func choose(type: UTType?, allowDirectories: Bool = false) -> URL? {
        let panel = NSOpenPanel()
        panel.canChooseDirectories = allowDirectories
        panel.canChooseFiles = true
        if allowDirectories { panel.message = "Choose a CSV folder or a saved Excel workbook." }
        if let type { panel.allowedContentTypes = [type] }
        return panel.runModal() == .OK ? panel.url : nil
    }

    private func inspect() {
        state.metadata = nil
        state.preview = nil
        state.result = nil
        let job = state.job
        guard !job.base.isEmpty, !job.inputs.isEmpty else { return }
        var args = ["job", "report", "inspect", "--inputs", job.inputs, "--workbook", job.base]
        if let sheet = job.workbook_input?.sheet {
            args += ["--input-sheet", sheet]
        } else if let table = job.workbook_input?.table {
            args += ["--input-table", table]
        }
        start(args, activity: "Reading workbook and source columns…") { (inputs: ReportInputs) in
            state.metadata = inputs
            if state.job.table.isEmpty, inputs.tables.count == 1 {
                state.job.table = inputs.tables[0].name
            }
        }
    }

    private func openJob() {
        guard let file = choose(type: .json) else { return }
        do {
            var loaded = try JSONDecoder().decode(ReportJob.self, from: Data(contentsOf: file))
            guard loaded.kind == "table_report", loaded.version == 1 else {
                throw ReportCommandError("Choose an OfficeRoutines report job.")
            }
            let directory = file.deletingLastPathComponent()
            loaded.base = URL(fileURLWithPath: loaded.base, relativeTo: directory).path
            loaded.inputs = URL(fileURLWithPath: loaded.inputs, relativeTo: directory).path
            state.job = loaded
            state.jobName = file.lastPathComponent
            inspect()
        } catch {
            state.tone = .error
            state.status = error.localizedDescription
        }
    }

    private func saveJob() {
        let panel = NSSavePanel()
        panel.allowedContentTypes = [.json]
        panel.nameFieldStringValue = "Report.job.json"
        guard panel.runModal() == .OK, let file = panel.url else { return }
        do {
            let encoder = JSONEncoder()
            encoder.outputFormatting = [.prettyPrinted, .sortedKeys]
            try encoder.encode(prepared).write(to: file, options: .atomic)
            state.jobName = file.lastPathComponent
            state.tone = .success
            state.status = "Saved \(file.lastPathComponent)"
        } catch {
            state.tone = .error
            state.status = error.localizedDescription
        }
    }

    private func previewJob() {
        state.preview = nil
        start(["job", "report", "preview"], draft: prepared, activity: "Preparing preview…") { (plan: ReportPreview) in
            state.preview = (plan, UUID())
        }
    }

    private func runJob() {
        let panel = NSSavePanel()
        if let xlsx = UTType(filenameExtension: "xlsx") { panel.allowedContentTypes = [xlsx] }
        panel.nameFieldStringValue = state.job.mode == .refresh ? "Updated report.xlsx" : "Report.xlsx"
        panel.message = "Choose a new file for the verified copy."
        guard panel.runModal() == .OK, let file = panel.url else { return }
        state.result = nil
        start(["job", "run", "--output", file.path], draft: prepared, activity: "Creating and verifying the report…") { (receipt: ReportReceipt) in
            state.result = URL(fileURLWithPath: receipt.output)
            state.tone = .success
            state.status = "Verified \(receipt.rows) \(receipt.rows == 1 ? "row" : "rows")."
        }
    }

    private func start<T: Decodable>(
        _ args: [String], draft: ReportJob? = nil, activity: String, onSuccess: @escaping (T) -> Void
    ) {
        state.isWorking = true
        state.tone = .info
        state.status = activity
        DispatchQueue.global(qos: .userInitiated).async {
            let outcome = Result { try JSONDecoder().decode(T.self, from: runReportCommand(args, draft: draft)) }
            DispatchQueue.main.async {
                state.isWorking = false
                state.status = ""
                switch outcome {
                case .success(let value): onSuccess(value)
                case .failure(let error):
                    state.tone = .error
                    state.status = error.localizedDescription
                }
            }
        }
    }
}

private struct ReportCommandError: LocalizedError {
    let message: String
    init(_ message: String) { self.message = message }
    var errorDescription: String? { message }
}

func runReportCommand(_ arguments: [String], draft: (any Encodable)? = nil) throws -> Data {
    guard let binary = Bundle.main.executableURL?.deletingLastPathComponent().appendingPathComponent("ofrt"),
          FileManager.default.isExecutableFile(atPath: binary.path) else {
        throw ReportCommandError("The app is missing its OfficeRoutines command.")
    }
    var args = arguments
    var temporary: URL?
    defer {
        if let temporary { try? FileManager.default.removeItem(at: temporary) }
    }
    if let draft {
        let directory = FileManager.default.temporaryDirectory.appendingPathComponent("ofrt-\(UUID().uuidString)")
        try FileManager.default.createDirectory(at: directory, withIntermediateDirectories: false,
                                                attributes: [.posixPermissions: 0o700])
        temporary = directory
        let file = directory.appendingPathComponent("report.json")
        try JSONEncoder().encode(draft).write(to: file)
        args.append(file.path)
    }
    let process = Process()
    process.executableURL = binary
    process.arguments = args
    var environment = ProcessInfo.processInfo.environment
    environment["PATH"] = [environment["PATH"], "/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin"]
        .compactMap { $0 }.joined(separator: ":")
    process.environment = environment
    process.standardInput = FileHandle.nullDevice
    let pipe = Pipe()
    process.standardOutput = pipe
    process.standardError = pipe
    try process.run()
    let data = pipe.fileHandleForReading.readDataToEndOfFile()
    process.waitUntilExit()
    guard process.terminationStatus == 0 else {
        throw ReportCommandError(String(decoding: data, as: UTF8.self).trimmingCharacters(in: .whitespacesAndNewlines))
    }
    return data
}
