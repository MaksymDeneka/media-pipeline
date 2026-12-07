import Combine
import Foundation

struct ProfilePair: Codable, Identifiable, Equatable {
    let id: UUID
    let name: String
    let avatarID: UUID
    let bannerID: UUID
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
