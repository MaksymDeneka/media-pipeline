import AppKit
import QuickLook
import SwiftUI

struct ProfilesView: View {
    private enum Layout: String {
        case tiles, list, cards
    }

    private enum SortOrder: String, CaseIterable {
        case newest = "Newest first"
        case oldest = "Oldest first"
        case nameAscending = "Name (A–Z)"
        case nameDescending = "Name (Z–A)"

        func sort(_ pairs: [ProfilePair]) -> [ProfilePair] {
            switch self {
            case .newest: pairs
            case .oldest: Array(pairs.reversed())
            case .nameAscending: pairs.sorted { $0.name.localizedStandardCompare($1.name) == .orderedAscending }
            case .nameDescending: pairs.sorted { $0.name.localizedStandardCompare($1.name) == .orderedDescending }
            }
        }
    }

    @EnvironmentObject private var model: AppModel
    @ObservedObject var store: ProfilePairStore
    @ObservedObject var media: SavedMediaStore
    @ObservedObject var configuration: ConfigurationStore
    @AppStorage("profilesWorkspace") private var workspace = "LC"
    @AppStorage("profilesPreset") private var preset = "image-clean"
    @AppStorage("profilesTab") private var tabID = SavedMediaCollection.library.id.uuidString
    @AppStorage("profilesLayout") private var layout = Layout.tiles
    @AppStorage("profilesSortOrder") private var sortOrder = SortOrder.newest
    @State private var draft: ProfilePairDraft?
    @State private var pairToRemove: ProfilePair?
    @State private var search = ""
    @FocusState private var isSearching: Bool
    @State private var showsTabEditor = false
    @State private var selectedPairID: UUID?
    @State private var selectedRole = ProfileImageRole.avatar
    @State private var previewURL: URL?

    private var activeTab: SavedMediaCollection {
        media.collections.first { $0.id.uuidString == tabID }
            ?? media.collections.first { $0.id == SavedMediaCollection.library.id }
            ?? .library
    }

    private var canCopy: Bool {
        configuration.workspaces.contains(workspace)
            && configuration.enabledPresetNames.contains(preset)
            && !configuration.hasUnsavedChanges
            && model.canQuickCopySavedMedia
    }

    var body: some View {
        let images = media.items.filter(\.isImage)
        let imageByID = Dictionary(uniqueKeysWithValues: images.map { ($0.id, $0) })
        let tab = activeTab
        let tabPairs = store.pairs(in: tab.id, collections: media.collections)
        let query = search.trimmingCharacters(in: .whitespacesAndNewlines)
        let pairs = sortOrder.sort(tabPairs.filter {
            query.isEmpty || $0.name.localizedStandardContains(query)
                || imageByID[$0.avatarID]?.name.localizedStandardContains(query) == true
                || imageByID[$0.bannerID]?.name.localizedStandardContains(query) == true
        })
        VStack(alignment: .leading, spacing: 0) {
            toolbar(canAdd: !images.isEmpty && store.loadError == nil)
            Divider()
            browserToolbar
            Divider()
            SavedMediaTabBar(
                store: media, profiles: store, isEditing: $showsTabEditor,
                activeTab: tab, selectTab: selectTab
            )
            Divider()
            if let error = store.loadError {
                emptyState("Profile pairs unavailable", detail: error, symbol: "exclamationmark.circle")
            } else if tabPairs.isEmpty {
                emptyState(
                    "No profile pairs in \(tab.name)",
                    detail: images.isEmpty
                        ? "Save images in Saved Media to use as avatars and banners."
                        : "Add a pair using images from Saved Media.",
                    symbol: "person.crop.rectangle"
                )
            } else if pairs.isEmpty {
                VStack(spacing: 10) {
                    Text("No matching profile pairs").font(.headline)
                    Button("Clear Search") { search = "" }
                }
                .frame(maxWidth: .infinity, maxHeight: .infinity)
            } else {
                pairBrowser(pairs, images: imageByID).id(tab.id)
                if let pair = pairs.first(where: { $0.id == selectedPairID }) {
                    Divider()
                    selectionControls(pair, images: imageByID)
                }
            }
        }
        .navigationTitle("Profiles")
        .onAppear {
            repairCopyOptions()
            repairSelection(in: pairs)
        }
        .onChange(of: pairs) { repairSelection(in: $0) }
        .onChange(of: configuration.enabledPresetNames) { _ in repairCopyOptions() }
        .quickLookPreview($previewURL)
        .sheet(item: $draft) { pair in
            ProfilePairEditor(draft: pair, media: media, store: store)
        }
        .confirmationDialog("Remove \(pairToRemove?.name ?? "profile pair")?", isPresented: Binding(
            get: { pairToRemove != nil },
            set: { if !$0 { pairToRemove = nil } }
        ), presenting: pairToRemove) { pair in
            Button("Remove Pair", role: .destructive) {
                do { try store.remove(pair) }
                catch { model.errorMessage = error.localizedDescription }
            }
        } message: { _ in
            Text("Both images will still be available in Saved Media.")
        }
    }

    private func toolbar(canAdd: Bool) -> some View {
        VStack(alignment: .leading, spacing: 8) {
            HStack(spacing: 12) {
                Picker("Workspace", selection: $workspace) {
                    ForEach(configuration.workspaces, id: \.self) { Text($0).tag($0) }
                }
                .fixedSize()
                Picker("Preset", selection: $preset) {
                    if configuration.enabledPresetNames.isEmpty { Text("No enabled presets").tag("") }
                    ForEach(configuration.enabledPresetNames, id: \.self) { Text($0).tag($0) }
                }
                .fixedSize(horizontal: true, vertical: false)
                Spacer()
                Button("Add Pair…") { draft = ProfilePairDraft(collectionID: activeTab.id) }
                    .disabled(!canAdd)
            }
            if configuration.hasUnsavedChanges {
                Text("Save changes to make copies.")
                    .font(.caption).foregroundStyle(.secondary)
            }
        }
        .padding(.horizontal, 22)
        .padding(.vertical, 14)
    }

    private var browserToolbar: some View {
        HStack(spacing: 12) {
            HStack(spacing: 6) {
                Image(systemName: "magnifyingglass")
                    .foregroundStyle(.secondary)
                    .accessibilityHidden(true)
                TextField("Search profiles", text: $search)
                    .textFieldStyle(.plain)
                    .focused($isSearching)
                if !search.isEmpty {
                    Button { search = "" } label: {
                        Image(systemName: "xmark.circle.fill").foregroundStyle(.secondary)
                    }
                    .buttonStyle(.plain)
                    .accessibilityLabel("Clear search")
                }
            }
            .padding(.horizontal, 8)
            .frame(height: 25)
            .frame(minWidth: 145, maxWidth: 235)
            .background(Color.primary.opacity(0.06), in: RoundedRectangle(cornerRadius: 6))
            Spacer(minLength: 0)
            Picker("Sort by", selection: $sortOrder) {
                ForEach(SortOrder.allCases, id: \.self) { Text($0.rawValue).tag($0) }
            }
            .fixedSize()
            Picker("Layout", selection: $layout) {
                Label("Tiles", systemImage: "square.grid.2x2").tag(Layout.tiles)
                Label("List", systemImage: "list.bullet").tag(Layout.list)
                Label("Cards", systemImage: "person.crop.rectangle").tag(Layout.cards)
            }
            .pickerStyle(.segmented)
            .labelsHidden()
            .fixedSize()
        }
        .padding(.horizontal, 22)
        .padding(.vertical, 10)
    }

    private func pairBrowser(_ pairs: [ProfilePair], images: [UUID: SavedMedia]) -> some View {
        ScrollViewReader { proxy in
            Group {
                switch layout {
                case .tiles:
                    ScrollView {
                        LazyVGrid(columns: [GridItem(.adaptive(minimum: 195), spacing: 14)], spacing: 14) {
                            ForEach(pairs) { pair in pairCard(pair, images: images, compact: true) }
                        }
                        .padding(22)
                    }
                case .list:
                    List(selection: $selectedPairID) {
                        ForEach(pairs) { pair in
                            pairRow(pair, images: images).tag(pair.id)
                        }
                    }
                case .cards:
                    ScrollView {
                        LazyVStack(spacing: 18) {
                            ForEach(pairs) { pair in pairCard(pair, images: images, compact: false) }
                        }
                        .frame(maxWidth: 650)
                        .padding(22)
                        .frame(maxWidth: .infinity)
                    }
                }
            }
            .onChange(of: layout) { _ in
                if let selectedPairID { proxy.scrollTo(selectedPairID) }
            }
        }
    }

    private func pairCard(_ pair: ProfilePair, images: [UUID: SavedMedia], compact: Bool) -> some View {
        let isSelected = selectedPairID == pair.id
        let outline = RoundedRectangle(cornerRadius: 10)
        return VStack(alignment: .leading, spacing: 0) {
            ProfileHeader(avatarDiameter: compact ? 46 : 94) {
                imageButton(.banner, pair: pair, item: images[pair.bannerID], displayWidth: compact ? 320 : nil)
            } avatar: {
                imageButton(.avatar, pair: pair, item: images[pair.avatarID], displayWidth: compact ? 92 : nil)
            }
            .overlay(alignment: .bottomTrailing) {
                copyBadge(for: pair).padding(.trailing, 7).padding(.bottom, 4)
            }
            HStack(spacing: 8) {
                Button {
                    select(pair)
                } label: {
                    Text(pair.name)
                        .font(compact ? .body : .title2.bold())
                        .lineLimit(1)
                        .frame(maxWidth: .infinity, alignment: .leading)
                        .contentShape(Rectangle())
                }
                .buttonStyle(.plain)
                .help(pair.name)
                .accessibilityAddTraits(isSelected ? .isSelected : [])
                pairMenu(pair)
            }
            .padding(.horizontal, 12)
            .padding(.vertical, compact ? 6 : 10)
        }
        .background(isSelected ? Color.accentColor.opacity(0.17) : profileBackground, in: outline)
        .clipShape(outline)
        .overlay {
            outline.strokeBorder(isSelected ? Color.accentColor : Color.primary.opacity(0.12), lineWidth: isSelected ? 2 : 1)
                .allowsHitTesting(false)
        }
        .contextMenu { pairActions(pair) }
    }

    private func pairRow(_ pair: ProfilePair, images: [UUID: SavedMedia]) -> some View {
        HStack(spacing: 10) {
            imageButton(.avatar, pair: pair, item: images[pair.avatarID], displayWidth: 80)
                .frame(width: 38, height: 38)
                .clipShape(Circle())
            imageButton(.banner, pair: pair, item: images[pair.bannerID], displayWidth: 192)
                .frame(width: 113, height: 38)
                .clipShape(RoundedRectangle(cornerRadius: 5))
            Text(pair.name).lineLimit(1).help(pair.name)
            Spacer(minLength: 8)
            copyBadge(for: pair)
            pairMenu(pair)
        }
        .padding(.vertical, 4)
        .contentShape(Rectangle())
        .contextMenu { pairActions(pair) }
    }

    @ViewBuilder
    private func imageButton(_ role: ProfileImageRole, pair: ProfilePair, item: SavedMedia?, displayWidth: CGFloat?) -> some View {
        if let item {
            let source = ProfileImageSelection(pairID: pair.id, role: role)
            let output = model.savedMediaCopy?.readyFile(for: source, itemID: item.id)
            let image = Button { select(pair, role: role) } label: {
                MediaThumbnail(
                    url: media.sourceURL(for: item), isImage: true, size: role.thumbnailSize, displayWidth: displayWidth
                )
                .contentShape(role.shape)
                .accessibilityHidden(true)
            }
            .buttonStyle(.plain)
            .savedMediaQuickCopy(help: output == nil ? "Command-click to make and copy one" : "Drag the processed copy") {
                copy(item, in: pair, role: role)
            }
            .accessibilityLabel(role.rawValue)
            .accessibilityValue(item.name)
            .accessibilityAddTraits(selectedPairID == pair.id && selectedRole == role ? .isSelected : [])
            if let output {
                image
                    .overlay {
                        role.shape.stroke(.green, lineWidth: 4)
                            .clipShape(role.shape)
                            .allowsHitTesting(false)
                    }
                    .overlay {
                        ProfileFileDragSource(
                            file: output,
                            isRound: role == .avatar,
                            onSelect: { select(pair, role: role) },
                            onCopy: { copy(item, in: pair, role: role) }
                        )
                    }
            } else {
                image
            }
        } else {
            Image(systemName: role.symbol)
                .foregroundStyle(.secondary)
                .frame(maxWidth: .infinity, maxHeight: .infinity)
                .background(Color.primary.opacity(0.08))
                .accessibilityLabel("\(role.rawValue) removed")
                .help("Edit this pair to choose a replacement from Saved Media.")
        }
    }

    @ViewBuilder
    private func copyBadge(for pair: ProfilePair) -> some View {
        if let copy = model.savedMediaCopy, let source = copy.profileImage,
           source.pairID == pair.id, copy.itemID == pair.imageID(for: source.role) {
            SavedMediaCopyBadge(itemID: copy.itemID)
        }
    }

    private func pairMenu(_ pair: ProfilePair) -> some View {
        Menu {
            pairActions(pair)
        } label: {
            Image(systemName: "ellipsis.circle")
        }
        .menuStyle(.borderlessButton)
        .fixedSize()
        .accessibilityLabel("Actions for \(pair.name)")
    }

    @ViewBuilder
    private func pairActions(_ pair: ProfilePair) -> some View {
        Button("Edit Pair…") { draft = ProfilePairDraft(pair) }
        Menu("Move to Tab") {
            ForEach(media.collections.filter { $0.id != activeTab.id }) { tab in
                Button(tab.name) {
                    var moved = pair
                    moved.collectionID = tab.id
                    do { try store.save(moved) }
                    catch { model.errorMessage = error.localizedDescription }
                }
            }
        }
        .disabled(media.collections.count < 2)
        Button("Remove Pair…", role: .destructive) { pairToRemove = pair }
    }

    private func selectionControls(_ pair: ProfilePair, images: [UUID: SavedMedia]) -> some View {
        let item = images[pair.imageID(for: selectedRole)]
        return HStack(spacing: 8) {
            Text(item?.name ?? "\(selectedRole.rawValue) removed")
                .font(.headline).lineLimit(1).truncationMode(.middle)
            Spacer(minLength: 8)
            Button("Make One & Copy") {
                if let item { copy(item, in: pair, role: selectedRole) }
            }
            .keyboardShortcut(.return, modifiers: .option)
            .help("Command-click any item, or press Option-Return for the selection")
            .disabled(!canCopy || item == nil)
            Button("Preview") {
                if let item { previewURL = media.sourceURL(for: item) }
            }
            .keyboardShortcut(!isSearching && draft == nil && !showsTabEditor && pairToRemove == nil
                              ? KeyboardShortcut(.space, modifiers: []) : nil)
            .help("Quick Look (Space)")
            .disabled(item == nil)
        }
        .padding(.horizontal, 22)
        .padding(.vertical, 12)
    }

    private func emptyState(_ title: String, detail: String, symbol: String) -> some View {
        VStack(spacing: 10) {
            Image(systemName: symbol)
                .font(.system(size: 34)).foregroundStyle(.secondary).accessibilityHidden(true)
            Text(title).font(.headline)
            Text(detail).foregroundStyle(.secondary).multilineTextAlignment(.center)
            if media.items.allSatisfy({ !$0.isImage }) && store.loadError == nil {
                Button("Open Saved Media") { model.selection = .savedMedia }
            }
        }
        .padding(22)
        .frame(maxWidth: .infinity, maxHeight: .infinity)
    }

    private func selectTab(_ id: UUID) {
        guard id.uuidString != tabID else { return }
        tabID = id.uuidString
        search = ""
        selectedPairID = nil
    }

    private func select(_ pair: ProfilePair, role: ProfileImageRole? = nil) {
        selectedPairID = pair.id
        if let role { selectedRole = role }
        isSearching = false
    }

    private func copy(_ item: SavedMedia, in pair: ProfilePair, role: ProfileImageRole) {
        select(pair, role: role)
        let requestedPreset = preset
        let requestedWorkspace = workspace
        let source = ProfileImageSelection(pairID: pair.id, role: role)
        Task {
            guard canCopy else { return }
            await model.makeOneAndCopy(item, preset: requestedPreset, workspace: requestedWorkspace, profileImage: source)
        }
    }

    private func repairSelection(in pairs: [ProfilePair]) {
        if !pairs.contains(where: { $0.id == selectedPairID }) {
            selectedPairID = pairs.first?.id
        }
    }

    private func repairCopyOptions() {
        if !configuration.workspaces.contains(workspace) { workspace = configuration.workspaces.first ?? "" }
        if !configuration.enabledPresetNames.contains(preset) { preset = configuration.enabledPresetNames.first ?? "" }
    }
}

private extension ProfilePair {
    func imageID(for role: ProfileImageRole) -> UUID {
        role == .avatar ? avatarID : bannerID
    }
}

private extension ProfileImageRole {
    var symbol: String { self == .avatar ? "person.crop.square" : "photo" }
    var shape: AnyShape { self == .avatar ? AnyShape(Circle()) : AnyShape(Rectangle()) }
    var thumbnailSize: MediaThumbnail.Size { self == .avatar ? .profileAvatar : .profileBanner }
}

private var profileBackground: Color { Color(nsColor: .windowBackgroundColor) }

private struct ProfileHeader<Banner: View, Avatar: View>: View {
    let avatarDiameter: CGFloat
    @ViewBuilder let banner: Banner
    @ViewBuilder let avatar: Avatar

    var body: some View {
        Color.clear.aspectRatio(3, contentMode: .fit)
            .overlay { banner.clipped() }
            .padding(.bottom, avatarDiameter / 2)
            .overlay(alignment: .bottomLeading) {
                avatar
                    .frame(width: avatarDiameter, height: avatarDiameter)
                    .clipShape(Circle())
                    .padding(4)
                    .background(profileBackground, in: Circle())
                    .padding(.leading, 16)
            }
    }
}

private struct ProfilePairDraft: Identifiable {
    let id: UUID
    var name: String
    var avatarID: UUID?
    var bannerID: UUID?
    let isNew: Bool
    let collectionID: UUID?

    init(_ pair: ProfilePair? = nil, collectionID: UUID? = nil) {
        id = pair?.id ?? UUID()
        name = pair?.name ?? ""
        avatarID = pair?.avatarID
        bannerID = pair?.bannerID
        isNew = pair == nil
        self.collectionID = pair?.collectionID ?? collectionID
    }
}

private struct ProfilePairEditor: View {
    @Environment(\.dismiss) private var dismiss
    @ObservedObject var media: SavedMediaStore
    let store: ProfilePairStore
    @State private var draft: ProfilePairDraft
    @State private var role = ProfileImageRole.avatar
    @State private var search = ""
    @State private var error: String?

    init(draft: ProfilePairDraft, media: SavedMediaStore, store: ProfilePairStore) {
        _draft = State(initialValue: draft)
        self.media = media
        self.store = store
    }

    var body: some View {
        let images = media.items.filter(\.isImage)
        let avatar = images.first { $0.id == draft.avatarID }
        let banner = images.first { $0.id == draft.bannerID }
        let query = search.trimmingCharacters(in: .whitespacesAndNewlines)
        let matches = query.isEmpty ? images : images.filter { $0.name.localizedStandardContains(query) }
        let name = draft.name.trimmingCharacters(in: .whitespacesAndNewlines)
        VStack(alignment: .leading, spacing: 12) {
            Text(draft.isNew ? "Add Profile Pair" : "Edit Profile Pair").font(.title2.weight(.semibold))
            TextField("Pair Name", text: $draft.name).textFieldStyle(.roundedBorder)
            ProfileHeader(avatarDiameter: 80) {
                slot(.banner, item: banner)
            } avatar: {
                slot(.avatar, item: avatar)
            }
            .clipShape(RoundedRectangle(cornerRadius: 8))
            TextField("Search saved images for \(role.rawValue.lowercased())", text: $search)
                .textFieldStyle(.roundedBorder)
            ScrollView {
                if matches.isEmpty {
                    Text("No matching saved images").foregroundStyle(.secondary).padding(12)
                } else {
                    LazyVStack(alignment: .leading, spacing: 2) {
                        ForEach(matches) { item in imageOption(item) }
                    }
                    .padding(4)
                }
            }
            .frame(height: 165)
            .background(Color.primary.opacity(0.04), in: RoundedRectangle(cornerRadius: 7))
            if let error { Text(error).font(.caption).foregroundStyle(.red) }
            HStack {
                Spacer()
                Button("Cancel") { dismiss() }.keyboardShortcut(.cancelAction)
                Button("Save Pair") {
                    guard let avatar, let banner else { return }
                    do {
                        try store.save(ProfilePair(
                            id: draft.id, name: name, avatarID: avatar.id, bannerID: banner.id,
                            collectionID: draft.collectionID
                        ))
                        dismiss()
                    } catch { self.error = error.localizedDescription }
                }
                .keyboardShortcut(.defaultAction)
                .disabled(name.isEmpty || avatar == nil || banner == nil)
            }
        }
        .padding(22)
        .frame(width: 550)
    }

    private func slot(_ target: ProfileImageRole, item: SavedMedia?) -> some View {
        let selected = target == role
        return Button { role = target } label: {
            Group {
                if let item {
                    MediaThumbnail(url: media.sourceURL(for: item), isImage: true, size: target.thumbnailSize)
                        .id(item.id)
                        .accessibilityHidden(true)
                } else {
                    missingPreview(target, label: "Choose \(target.rawValue.lowercased())")
                }
            }
            .contentShape(target.shape)
            .overlay {
                target.shape.stroke(selected ? Color.accentColor : Color.primary.opacity(0.12), lineWidth: 4)
                    .clipShape(target.shape)
                    .allowsHitTesting(false)
            }
        }
        .buttonStyle(.plain)
        .accessibilityLabel("Choose \(target.rawValue.lowercased())")
        .accessibilityValue(item?.name ?? "No image chosen")
        .accessibilityAddTraits(selected ? .isSelected : [])
    }

    private func imageOption(_ item: SavedMedia) -> some View {
        let chosen = item.id == (role == .avatar ? draft.avatarID : draft.bannerID)
        return Button {
            if role == .avatar { draft.avatarID = item.id }
            else { draft.bannerID = item.id }
        } label: {
            HStack(spacing: 10) {
                MediaThumbnail(url: media.sourceURL(for: item), isImage: true).accessibilityHidden(true)
                Text(item.name).lineLimit(1).truncationMode(.middle)
                Spacer()
                if chosen { Image(systemName: "checkmark").foregroundStyle(Color.accentColor) }
            }
            .padding(4)
            .background(chosen ? Color.accentColor.opacity(0.15) : Color.clear, in: RoundedRectangle(cornerRadius: 6))
            .contentShape(Rectangle())
        }
        .buttonStyle(.plain)
        .accessibilityAddTraits(chosen ? .isSelected : [])
    }
}

private func missingPreview(_ role: ProfileImageRole, label: String) -> some View {
    VStack(spacing: 5) {
        Image(systemName: role.symbol).font(.title2).accessibilityHidden(true)
        Text(label).font(.caption).multilineTextAlignment(.center)
    }
    .foregroundStyle(.secondary)
    .frame(maxWidth: .infinity, maxHeight: .infinity)
    .background(Color.primary.opacity(0.08))
}
