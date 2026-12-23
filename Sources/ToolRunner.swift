import Foundation

/// Runs one of the app's small Python tools (merging, building Office files) under LibreOffice's own Python.
/// These are short-lived, separate from the warm engine: they can run while it is busy and can't disturb it.
enum ToolRunner {
    struct Failure: LocalizedError {
        let message: String
        var errorDescription: String? { message }
    }

    private struct Reply: Decodable { var ok: Bool; var error: String? }

    /// `script` is a file in the app's Resources, without ".py". Throws the tool's own message if it reports a problem.
    static func run(_ script: String, _ arguments: [String], timeout: Duration = .seconds(300)) async throws {
        guard let path = EnginePaths.tool(script) else {
            throw Failure(message: "A part of the app is missing. Reinstall Word to PDF.")
        }
        let process = Process()
        let output = Pipe()
        var environment = ProcessInfo.processInfo.environment
        environment["PATH"] = "/usr/bin:/bin:/usr/sbin:/sbin"
        environment["PYTHONDONTWRITEBYTECODE"] = "1"   // never write __pycache__ into the signed bundle
        environment["LANG"] = environment["LANG"] ?? "en_US.UTF-8"
        process.executableURL = EnginePaths.python
        process.arguments = [path.path] + arguments
        process.environment = environment
        process.standardInput = FileHandle.nullDevice
        process.standardOutput = output
        process.standardError = FileHandle.nullDevice

        let (finished, signal) = AsyncStream<Void>.makeStream()
        process.terminationHandler = { _ in signal.finish() }
        do { try process.run() } catch {
            throw Failure(message: "Couldn’t start a part of the app (\(error.localizedDescription))")
        }
        let watchdog = Task {
            try await Task.sleep(for: timeout)
            if process.isRunning { kill(process.processIdentifier, SIGKILL) }
        }
        defer { watchdog.cancel() }

        let handle = output.fileHandleForReading
        let data = await Task.detached { handle.readDataToEndOfFile() }.value   // the reply is one short line
        for await _ in finished {}

        let last = String(decoding: data, as: UTF8.self).split(separator: "\n").last.map(String.init) ?? ""
        guard let reply = try? JSONDecoder().decode(Reply.self, from: Data(last.utf8)) else {
            throw Failure(message: "This file couldn’t be processed.")
        }
        if !reply.ok { throw Failure(message: reply.error ?? "This file couldn’t be processed.") }
    }

    /// Writes `spec` as JSON next to the job's other temporary files and passes it to the tool.
    static func run(_ script: String, _ command: String, spec: some Encodable, in folder: URL, output: URL) async throws {
        let file = folder.appendingPathComponent(UUID().uuidString + ".json")
        try JSONEncoder().encode(spec).write(to: file)
        defer { try? FileManager.default.removeItem(at: file) }
        try await run(script, [command, file.path, output.path])
    }
}
