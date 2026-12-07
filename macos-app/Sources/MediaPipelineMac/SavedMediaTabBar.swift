import SwiftUI

struct SavedMediaTabBar: View {
    @EnvironmentObject private var model: AppModel
    @ObservedObject var store: SavedMediaStore
    @ObservedObject var profiles: ProfilePairStore
    @Binding var isEditing: Bool
    let activeTab: SavedMediaCollection
    let selectTab: (UUID) -> Void
    @State private var editingTab: SavedMediaCollection?
    @State private var tabName = ""
    @State private var tabError: String?

    var body: some View {
        HStack(spacing: 10) {
            ViewThatFits(in: .horizontal) {
                tabButtons.fixedSize(horizontal: true, vertical: false)
                ScrollViewReader { proxy in
                    ScrollView(.horizontal, showsIndicators: false) { tabButtons }
                        .onChange(of: activeTab.id.uuidString) { proxy.scrollTo($0, anchor: .center) }
                        .onAppear { proxy.scrollTo(activeTab.id.uuidString, anchor: .center) }
                }
            }
            .frame(height: 24)
            Button { editTab() } label: { Image(systemName: "plus") }
                .accessibilityLabel("New tab")
                .help("New tab")
            Spacer(minLength: 0)
        }
        .padding(.horizontal, 22)
        .padding(.vertical, 7)
        .sheet(isPresented: $isEditing) { tabEditor }
    }

    private var tabButtons: some View {
        HStack(spacing: 6) {
            ForEach(store.collections) { tab in
                let isSelected = tab.id == activeTab.id
                Button { selectTab(tab.id) } label: {
                    Text(tab.name)
                        .lineLimit(1)
                        .fontWeight(isSelected ? .semibold : .regular)
                        .padding(.horizontal, 12)
                        .padding(.vertical, 4)
                        .frame(maxWidth: 180)
                        .background(isSelected ? Color.accentColor.opacity(0.20) : Color.primary.opacity(0.06),
                                    in: RoundedRectangle(cornerRadius: 5))
                        .contentShape(Rectangle())
                }
                .buttonStyle(.plain)
                .accessibilityAddTraits(isSelected ? .isSelected : [])
                .help(tab.name)
                .id(tab.id.uuidString)
                .contextMenu {
                    Button("Rename Tab…") { editTab(tab) }
                    if tab.id != SavedMediaCollection.library.id {
                        Button("Delete Empty Tab", role: .destructive) {
                            guard canDelete(tab) else { return }
                            do {
                                try store.removeCollection(tab.id)
                                if activeTab.id == tab.id { selectTab(SavedMediaCollection.library.id) }
                            } catch { model.errorMessage = error.localizedDescription }
                        }
                        .disabled(!canDelete(tab))
                    }
                }
            }
        }
    }

    private var tabEditor: some View {
        VStack(alignment: .leading, spacing: 12) {
            Text(editingTab == nil ? "New Tab" : "Rename Tab").font(.headline)
            TextField("Tab name", text: $tabName).textFieldStyle(.roundedBorder)
            if let tabError { Text(tabError).font(.caption).foregroundStyle(.red) }
            HStack {
                Spacer()
                Button("Cancel") { isEditing = false }.keyboardShortcut(.cancelAction)
                Button(editingTab == nil ? "Create" : "Rename") {
                    do {
                        if let editingTab {
                            try store.renameCollection(editingTab.id, to: tabName)
                        } else {
                            let tab = try store.createCollection(named: tabName)
                            selectTab(tab.id)
                        }
                        isEditing = false
                    } catch { tabError = error.localizedDescription }
                }
                .keyboardShortcut(.defaultAction)
                .disabled(tabName.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty)
            }
        }
        .padding(20)
        .frame(width: 320)
    }

    private func editTab(_ tab: SavedMediaCollection? = nil) {
        editingTab = tab
        tabName = tab?.name ?? ""
        tabError = nil
        isEditing = true
    }

    private func canDelete(_ tab: SavedMediaCollection) -> Bool {
        store.items(in: tab.id).isEmpty && profiles.pairs(in: tab.id, collections: store.collections).isEmpty
    }
}
