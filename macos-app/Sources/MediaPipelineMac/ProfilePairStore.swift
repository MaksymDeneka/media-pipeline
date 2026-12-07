import Combine
import Foundation

enum ProfileImageRole: String {
    case avatar = "Avatar"
    case banner = "Banner"
}

struct ProfileImageSelection: Equatable {
    let pairID: UUID
    let role: ProfileImageRole
}

struct ProfilePair: Codable, Identifiable, Equatable {
    let id: UUID
    let name: String
    let avatarID: UUID
    let bannerID: UUID
    var collectionID: UUID? = nil
}

@MainActor
final class ProfilePairStore: ObservableObject {
    @Published private(set) var pairs: [ProfilePair] = []
    private(set) var loadError: String?
    private let file: URL

    init(file: URL) {
        self.file = file
        do {
            pairs = try JSONDecoder().decode([ProfilePair].self, from: Data(contentsOf: file))
        } catch CocoaError.fileReadNoSuchFile {
            // A new library has no pairs yet.
        } catch {
            loadError = "Could not read profile pairs. \(error.localizedDescription)"
        }
    }

    func pairs(in collectionID: UUID, collections: [SavedMediaCollection]) -> [ProfilePair] {
        let knownIDs = Set(collections.map(\.id))
        return pairs.filter { pair in
            let id = pair.collectionID.flatMap { knownIDs.contains($0) ? $0 : nil }
            return (id ?? SavedMediaCollection.library.id) == collectionID
        }
    }

    func save(_ pair: ProfilePair) throws {
        var updated = pairs
        if let index = updated.firstIndex(where: { $0.id == pair.id }) {
            updated[index] = pair
        } else {
            updated.insert(pair, at: 0)
        }
        try write(updated)
    }

    func remove(_ pair: ProfilePair) throws {
        try write(pairs.filter { $0.id != pair.id })
    }

    private func write(_ updated: [ProfilePair]) throws {
        if let loadError { throw WorkerClientError.commandFailed(loadError) }
        try JSONEncoder().encode(updated).write(to: file, options: .atomic)
        pairs = updated
    }
}
