import AppKit
import SwiftUI

struct ProfilesView: View {
    @EnvironmentObject private var model: AppModel
    @ObservedObject var store: ProfilePairStore
    @ObservedObject var media: SavedMediaStore
    @ObservedObject var configuration: ConfigurationStore
    @AppStorage("profilesWorkspace") private var workspace = "LC"
    @AppStorage("profilesPreset") private var preset = "image-clean"
    @State private var draft: ProfilePairDraft?
    @State private var pairToRemove: ProfilePair?

    private var canCopy: Bool {
        configuration.workspaces.contains(workspace)
            && configuration.enabledPresetNames.contains(preset)
            && !configuration.hasUnsavedChanges
            && model.canQuickCopySavedMedia
    }

    var body: some View {
        let images = media.items.filter(\.isImage)
        let imageByID = Dictionary(uniqueKeysWithValues: images.map { ($0.id, $0) })
        VStack(alignment: .leading, spacing: 0) {
            toolbar(canAdd: !images.isEmpty && store.loadError == nil)
            Divider()
            if let error = store.loadError {
                emptyState("Profile pairs unavailable", detail: error, symbol: "exclamationmark.circle")
            } else if store.pairs.isEmpty {
                emptyState(
                    "No profile pairs yet",
                    detail: images.isEmpty
                        ? "Save images in Saved Media to use as avatars and banners."
                        : "Add a pair using images from Saved Media.",
                    symbol: "person.crop.rectangle"
                )
            } else {
                ScrollView {
                    LazyVStack(spacing: 18) {
                        ForEach(store.pairs) { pair in
                            pairCard(pair, avatar: imageByID[pair.avatarID], banner: imageByID[pair.bannerID])
                        }
                    }
                    .frame(maxWidth: 650)
                    .padding(22)
                    .frame(maxWidth: .infinity)
                }
            }
            if let copy = model.savedMediaCopy,
               let item = imageByID[copy.itemID],
               store.pairs.contains(where: { $0.avatarID == item.id || $0.bannerID == item.id }) {
                Divider()
                HStack(spacing: 8) {
                    Text(item.name).lineLimit(1).truncationMode(.middle)
                    SavedMediaCopyBadge(itemID: item.id)
                    Spacer(minLength: 0)
                }
                .font(.caption)
                .padding(.horizontal, 22)
                .padding(.vertical, 6)
            }
        }
        .navigationTitle("Profiles")
        .onAppear(perform: repairCopyOptions)
        .onChange(of: configuration.enabledPresetNames) { _ in repairCopyOptions() }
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
                Button {
                    draft = ProfilePairDraft()
                } label: {
                    Label("Add Pair…", systemImage: "plus")
                }
                .buttonStyle(.borderedProminent)
                .disabled(!canAdd)
            }
            Text(configuration.hasUnsavedChanges
                 ? "Save your changes in Presets or Settings to make copies."
                 : "⌘-click an avatar or banner to make a fresh copy and put it on the clipboard.")
                .font(.caption).foregroundStyle(.secondary)
        }
        .padding(.horizontal, 22)
        .padding(.vertical, 14)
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

    private func pairCard(_ pair: ProfilePair, avatar: SavedMedia?, banner: SavedMedia?) -> some View {
        let outline = RoundedRectangle(cornerRadius: 12)
        return VStack(alignment: .leading, spacing: 7) {
            ProfileHeader(avatarDiameter: 94) {
                copyPreview(.banner, item: banner)
            } avatar: {
                copyPreview(.avatar, item: avatar)
            }
            HStack(spacing: 8) {
                Text(pair.name).font(.title2.bold()).lineLimit(1).help(pair.name)
                Spacer(minLength: 4)
                copyButton(.avatar, item: avatar)
                copyButton(.banner, item: banner)
                Menu {
                    Button("Edit Pair…") { draft = ProfilePairDraft(pair) }
                    Button("Remove Pair…", role: .destructive) { pairToRemove = pair }
                } label: {
                    Image(systemName: "ellipsis.circle")
                }
                .menuStyle(.borderlessButton)
                .fixedSize()
                .accessibilityLabel("Actions for \(pair.name)")
            }
            .padding(.horizontal, 16)
            .padding(.bottom, 13)
        }
        .background(profileBackground, in: outline)
        .clipShape(outline)
        .overlay { outline.strokeBorder(Color.primary.opacity(0.12)).allowsHitTesting(false) }
    }

    @ViewBuilder
    private func copyPreview(_ role: ProfileImageRole, item: SavedMedia?) -> some View {
        if let item {
            MediaThumbnail(url: media.sourceURL(for: item), isImage: true, size: role.thumbnailSize)
                .contentShape(role.shape)
                .gesture(TapGesture().modifiers(.command).onEnded { copy(item) })
                .help("Command-click to make a fresh copy of \(item.name)")
                .accessibilityHidden(true)
        } else {
            missingPreview(role, label: "Image removed")
                .help("Edit this pair to choose a replacement from Saved Media.")
        }
    }

    private func copyButton(_ role: ProfileImageRole, item: SavedMedia?) -> some View {
        Button {
            if let item { copy(item) }
        } label: {
            Text("Copy \(role.rawValue)")
        }
        .disabled(item == nil || !canCopy)
        .fixedSize()
        .help(item.map { "Make a fresh copy of \($0.name)" } ?? "Choose a replacement in Edit Pair")
    }

    private func copy(_ item: SavedMedia) {
        guard canCopy else { return }
        let requestedPreset = preset
        let requestedWorkspace = workspace
        Task { await model.makeOneAndCopy(item, preset: requestedPreset, workspace: requestedWorkspace) }
    }

    private func repairCopyOptions() {
        if !configuration.workspaces.contains(workspace) { workspace = configuration.workspaces.first ?? "" }
        if !configuration.enabledPresetNames.contains(preset) { preset = configuration.enabledPresetNames.first ?? "" }
    }
}

private enum ProfileImageRole: String {
    case avatar = "Avatar"
    case banner = "Banner"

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

    init(_ pair: ProfilePair? = nil) {
        id = pair?.id ?? UUID()
        name = pair?.name ?? ""
        avatarID = pair?.avatarID
        bannerID = pair?.bannerID
        isNew = pair == nil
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
                        try store.save(ProfilePair(id: draft.id, name: name, avatarID: avatar.id, bannerID: banner.id))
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
