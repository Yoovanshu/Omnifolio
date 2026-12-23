import SwiftUI

struct ContentView: View {
    @EnvironmentObject private var queue: ConversionQueue
    @ObservedObject private var recognition = RecognitionStatus.shared
    @AppStorage(ConversionQueue.Settings.openWhenDone) private var openWhenDone = false
    @AppStorage(ConversionQueue.Settings.replaceExisting) private var replaceExisting = false
    @AppStorage("keepOnTop") private var keepOnTop = false
    @FocusState private var pagesFocused: Bool

    private var showsList: Bool { queue.isMerging && !queue.mergeItems.isEmpty }

    var body: some View {
        VStack(spacing: 10) {
            dropZone
            if showsList { MergeList() }
            formatRow
            if queue.isMerging { mergeRow } else { pagesRow }
        }
        .padding(12)
        .frame(width: queue.isMerging ? 400 : 320)      // the merge list needs room for file names
        .fixedSize(horizontal: false, vertical: true)
        .background(WindowLevelSetter(floating: keepOnTop))
    }

    // MARK: - Drop zone

    private var dropZone: some View {
        ZStack {
            RoundedRectangle(cornerRadius: 12, style: .continuous)
                .fill(queue.isDropTargeted ? Color.accentColor.opacity(0.12) : Color.primary.opacity(0.035))
            RoundedRectangle(cornerRadius: 12, style: .continuous)
                .strokeBorder(queue.isDropTargeted ? Color.accentColor : Color.secondary.opacity(0.35),
                              style: StrokeStyle(lineWidth: queue.isDropTargeted ? 2 : 1.25, dash: [6, 4]))
            statusContent
                .padding(.horizontal, 14)
        }
        .frame(height: 112)
        .contentShape(Rectangle())
        .onTapGesture { if !queue.isWorking { chooseFiles() } }
        .dropDestination(for: URL.self) { urls, _ in
            queue.enqueue(urls)
            return true
        } isTargeted: { targeted in
            withAnimation(.easeOut(duration: 0.12)) { queue.isDropTargeted = targeted }
            if targeted { queue.prewarm() }
        }
        .accessibilityElement(children: .combine)
        .accessibilityAddTraits(.isButton)
        .accessibilityHint("Drop Word, PowerPoint, PDF or photo files here, or activate to choose files")
        // Added after the accessibility modifiers so the ✕ stays its own control, reachable by VoiceOver.
        .overlay(alignment: .topTrailing) { clearButton }
    }

    @ViewBuilder
    private var clearButton: some View {
        if queue.canDismiss {
            Button { withAnimation(.easeOut(duration: 0.12)) { queue.dismiss() } } label: {
                Image(systemName: "xmark.circle.fill")
                    .font(.system(size: 15))
                    .foregroundStyle(.secondary)
                    .padding(8)
                    .contentShape(Rectangle())
            }
            .buttonStyle(.plain)
            .keyboardShortcut(.cancelAction)
            .help("Clear")
            .accessibilityLabel("Clear result")
        }
    }

    @ViewBuilder
    private var statusContent: some View {
        switch queue.status {
        case .idle:
            VStack(spacing: 6) {
                Image(systemName: queue.isMerging ? "square.stack.3d.up" : "arrow.down.doc")
                    .font(.system(size: 26, weight: .light))
                    .foregroundStyle(queue.isDropTargeted ? Color.accentColor : .secondary)
                Text(idleTitle)
                    .font(.headline)
                Text("Word, PowerPoint, PDF or photos, or click to choose")
                    .font(.caption)
                    .foregroundStyle(.secondary)
            }

        case let .working(name, index, total):
            VStack(spacing: 8) {
                ProgressView().controlSize(.small)
                Text(name)
                    .font(.callout.weight(.medium))
                    .lineLimit(1)
                    .truncationMode(.middle)
                Text(total > 1 ? "Converting \(index) of \(total)…" : "Converting…")
                    .font(.caption)
                    .foregroundStyle(.secondary)
                if isWaitingForRecognition([FileKind(URL(fileURLWithPath: name))].compactMap { $0 }) { recognitionNote }
            }

        case let .merging(done, total):
            VStack(spacing: 8) {
                ProgressView().controlSize(.small)
                Text(done < total ? "Converting \(done + 1) of \(total)…" : "Merging \(total) files…")
                    .font(.callout.weight(.medium))
                if isWaitingForRecognition(queue.mergeItems.map(\.kind)) { recognitionNote }
            }

        case let .finished(urls, problems):
            finishedView(urls, problems)

        case let .failed(message):
            VStack(spacing: 6) {
                Image(systemName: "exclamationmark.triangle.fill")
                    .font(.system(size: 20))
                    .foregroundStyle(.orange)
                Text(message)
                    .font(.caption)
                    .multilineTextAlignment(.center)
                    .lineLimit(4)
                    .textSelection(.enabled)
                    .help(message)
            }
        }
    }

    private func isWaitingForRecognition(_ kinds: [FileKind]) -> Bool {
        !recognition.isReady && (recognition.isWanted || queue.needsRecognition(kinds))
    }

    private var recognitionNote: some View {
        Text("Setting up text recognition. Only the first time, about a minute.")
            .font(.caption2)
            .foregroundStyle(.secondary)
    }

    private var idleTitle: String {
        if queue.isDropTargeted { return queue.isMerging ? "Release to add" : "Release to convert" }
        return queue.isMerging ? "Drop files to merge" : "Drop files here"
    }

    private func finishedView(_ urls: [URL], _ problems: [String]) -> some View {
        VStack(spacing: 8) {
            HStack(spacing: 8) {
                // Drag the result straight out into Mail, Slack, Finder…
                Image(nsImage: NSWorkspace.shared.icon(forFile: urls[0].path))
                    .resizable()
                    .frame(width: 30, height: 30)
                    .draggable(urls[0])
                    .help("Drag the file anywhere")
                VStack(alignment: .leading, spacing: 1) {
                    Text(urls.count == 1 ? urls[0].lastPathComponent : "\(urls.count) files created")
                        .font(.callout.weight(.medium))
                        .lineLimit(1)
                        .truncationMode(.middle)
                    if problems.isEmpty {
                        Label("Done", systemImage: "checkmark.circle.fill")
                            .font(.caption)
                            .foregroundStyle(.green)
                    } else {
                        Label(problems.count == 1 ? problems[0] : "\(problems.count) not converted (hover to see why)",
                              systemImage: "exclamationmark.triangle.fill")
                            .font(.caption)
                            .foregroundStyle(.orange)
                            .lineLimit(2)
                            .help(problems.joined(separator: "\n"))
                    }
                }
            }
            HStack(spacing: 8) {
                Button("Open") { urls.forEach { NSWorkspace.shared.open($0) } }
                Button("Show in Finder") { NSWorkspace.shared.activateFileViewerSelecting(urls) }
            }
            .controlSize(.small)
        }
    }

    // MARK: - Controls

    private var formatRow: some View {
        HStack(spacing: 8) {
            Picker("Convert to", selection: $queue.output) {
                ForEach(OutputFormat.allCases.filter { $0 != .original || queue.isMerging }) { Text($0.title).tag($0) }
            }
            .fixedSize()
            Spacer(minLength: 0)
            Toggle("Merge", isOn: $queue.isMerging)
                .toggleStyle(.checkbox)
                .help("Collect files in a list, put them in order, and make one file of them")
        }
        .disabled(queue.isWorking)
    }

    private var pagesRow: some View {
        HStack(spacing: 8) {
            Picker("Pages", selection: $queue.customPagesEnabled) {
                Text("All pages").tag(false)
                Text("Custom").tag(true)
            }
            .pickerStyle(.segmented)
            .labelsHidden()
            .fixedSize()
            .onChange(of: queue.customPagesEnabled) { _, enabled in pagesFocused = enabled }

            TextField("e.g. 1-3, 5, 8-", text: $queue.customPages)
                .textFieldStyle(.roundedBorder)
                .disabled(!queue.customPagesEnabled)
                .focused($pagesFocused)
                .foregroundStyle(queue.selectionError == nil ? Color.primary : Color.red)
                .help(queue.selectionError ?? "Pages to include, e.g. 1-3, 5, 8- (8 to the end)")
                .accessibilityLabel("Custom pages")

            optionsMenu
        }
        .disabled(!queue.output.allowsPageSelection)
    }

    private var mergeRow: some View {
        HStack(spacing: 8) {
            Button("Clear") { queue.clearMergeList() }
                .disabled(queue.mergeItems.isEmpty || queue.isWorking)
            Spacer(minLength: 0)
            Button(queue.mergeItems.count < 2 ? "Merge" : "Merge \(queue.mergeItems.count) files") { queue.merge() }
                .buttonStyle(.borderedProminent)
                .keyboardShortcut(.defaultAction)
                .disabled(!queue.canMerge)
                .help(queue.output == .original ? "Makes one file for each type that has two or more files" : "Makes one file, in the order of the list")
            optionsMenu
        }
    }

    private var optionsMenu: some View {
        Menu {
            Toggle("Open file when done", isOn: $openWhenDone)
            Toggle("Replace existing files", isOn: $replaceExisting)
            Toggle("Keep window on top", isOn: $keepOnTop)
        } label: {
            Image(systemName: "gearshape")
        }
        .menuStyle(.borderlessButton)
        .menuIndicator(.hidden)
        .fixedSize()
        .help("Options")
    }

    private func chooseFiles() { AppDelegate.chooseFiles() }
}

/// The files to merge, in order: drag rows, or use the arrows.
private struct MergeList: View {
    @EnvironmentObject private var queue: ConversionQueue

    private static let rowHeight: CGFloat = 30
    private static let visibleRows = 8

    var body: some View {
        List {
            ForEach(Array(queue.mergeItems.enumerated()), id: \.element.id) { index, item in
                row(item, number: index + 1)
                    .frame(height: Self.rowHeight - 4)
                    .listRowInsets(EdgeInsets(top: 2, leading: 4, bottom: 2, trailing: 4))
            }
            .onMove { queue.moveMergeItems(from: $0, to: $1) }
            .dropDestination(for: URL.self) { urls, position in queue.enqueue(urls, at: position) }
        }
        .listStyle(.bordered(alternatesRowBackgrounds: true))
        .environment(\.defaultMinListRowHeight, Self.rowHeight)
        .frame(height: CGFloat(min(queue.mergeItems.count, Self.visibleRows)) * Self.rowHeight + 12)
        .disabled(queue.isWorking)
    }

    private func row(_ item: ConversionQueue.MergeItem, number: Int) -> some View {
        HStack(spacing: 6) {
            Text("\(number)")
                .font(.caption.monospacedDigit())
                .foregroundStyle(.secondary)
                .frame(width: 20, alignment: .trailing)
            Image(nsImage: NSWorkspace.shared.icon(forFile: item.url.path))
                .resizable()
                .frame(width: 18, height: 18)
            Text(item.url.lastPathComponent)
                .lineLimit(1)
                .truncationMode(.middle)
                .help(item.url.path)
            Spacer(minLength: 4)
            stateIcon(item.state)
            if takesPages(item) {
                TextField("all pages", text: Binding { item.pages } set: { queue.setPages($0, for: item.id) })
                    .textFieldStyle(.roundedBorder)
                    .controlSize(.small)
                    .frame(width: 70)
                    .foregroundStyle(ConversionQueue.selectionError(item.pages) == nil ? Color.primary : Color.red)
                    .help(ConversionQueue.selectionError(item.pages) ?? "Pages to take from this file, e.g. 1-3, 5, 8-")
                    .accessibilityLabel("Pages from \(item.url.lastPathComponent)")
            }
            rowButton("chevron.up", "Move up") { queue.shiftMergeItem(item.id, by: -1) }
                .disabled(number == 1)
            rowButton("chevron.down", "Move down") { queue.shiftMergeItem(item.id, by: 1) }
                .disabled(number == queue.mergeItems.count)
            rowButton("xmark", "Remove from the list") { queue.removeMergeItem(item.id) }
        }
    }

    /// Photos have no pages to choose from, and merged Word or PowerPoint files take each file whole.
    private func takesPages(_ item: ConversionQueue.MergeItem) -> Bool {
        guard item.kind != .photo else { return false }
        return (queue.output == .original ? item.kind.sameFormat : queue.output).allowsPageSelection
    }

    @ViewBuilder
    private func stateIcon(_ state: ConversionQueue.MergeItem.State) -> some View {
        switch state {
        case .preparing: ProgressView().controlSize(.mini).help("Getting this file ready")
        case .ready: EmptyView()
        case .failed(let message):
            Image(systemName: "exclamationmark.triangle.fill").foregroundStyle(.orange).help(message)
        }
    }

    private func rowButton(_ symbol: String, _ label: String, action: @escaping () -> Void) -> some View {
        Button(action: action) { Image(systemName: symbol).frame(width: 14, height: 18).contentShape(Rectangle()) }
            .buttonStyle(.plain)
            .foregroundStyle(.secondary)
            .help(label)
            .accessibilityLabel(label)
    }
}

/// Applies the "Keep window on top" preference to the hosting window.
private struct WindowLevelSetter: NSViewRepresentable {
    let floating: Bool

    func makeNSView(context: Context) -> NSView { NSView() }

    func updateNSView(_ view: NSView, context: Context) {
        DispatchQueue.main.async {
            view.window?.level = floating ? .floating : .normal
        }
    }
}
