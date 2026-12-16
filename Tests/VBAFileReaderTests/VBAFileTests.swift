import XCTest
import DataStream
import CompoundFileReader
@testable import VBAFileReader

final class VBAFileTests: XCTestCase {
    func testExample() throws {
        do {
            let data = try getData(name: "VBA File", fileExtension: "doc")
            let parentFile = try CompoundFile(data: data)
            let file = try VBAFile(storage: parentFile.rootStorage["Macros"]!)
            XCTAssertEqual(3, file.vbaStorage.modules.count)
            for (_, module) in file.vbaStorage.modules {
                XCTAssertNotNil(module.sourceCode)
            }
        }
    }

    static var allTests = [
        ("testExample", testExample),
    ]
}
