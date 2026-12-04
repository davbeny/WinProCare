// swift-tools-version:5.9
import PackageDescription

let package = Package(
    name: "MacCare",
    platforms: [.macOS(.v13)],
    targets: [
        .target(name: "MacCareCore"),
        .executableTarget(name: "MacCare", dependencies: ["MacCareCore"]),
        .testTarget(name: "MacCareCoreTests", dependencies: ["MacCareCore"])
    ]
)
