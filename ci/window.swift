import CoreGraphics
import Foundation

let list = CGWindowListCopyWindowInfo([.optionOnScreenOnly], kCGNullWindowID) as? [[String: Any]] ?? []
let found = list.contains { ($0[kCGWindowOwnerName as String] as? String) == "MacCare" }
print(found ? "Window displayed." : "No MacCare window.")
exit(found ? 0 : 1)
