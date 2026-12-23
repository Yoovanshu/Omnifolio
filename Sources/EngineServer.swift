import Foundation

/// Where the bundled conversion engine and its working files live.
enum EnginePaths {
    static let libreOffice = Bundle.main.bundleURL
        .appendingPathComponent("Contents/Resources/LibreOffice.app", isDirectory: true)
    static var soffice: URL { libreOffice.appendingPathComponent("Contents/MacOS/soffice") }
    /// LibreOffice's own Python launcher; the only interpreter that can import its `uno` module.
    static var python: URL { libreOffice.appendingPathComponent("Contents/Resources/python") }
    static var serverScript: URL? { tool("lo_server") }
    static func tool(_ name: String) -> URL? { Bundle.main.url(forResource: name, withExtension: "py") }

    /// Nothing is ever written inside the app bundle: that would break its code signature.
    static let supportDir = FileManager.default.urls(for: .applicationSupportDirectory, in: .userDomainMask)[0]
        .appendingPathComponent("Word to PDF", isDirectory: true)
    static let profile = supportDir.appendingPathComponent("LibreOfficeProfile", isDirectory: true)
    /// The second engine, used for big batches, needs its own: LibreOffice allows one process per profile.
    static let helperProfile = supportDir.appendingPathComponent("LibreOfficeProfile-2", isDirectory: true)
    static let oneShotProfile = supportDir.appendingPathComponent("LibreOfficeProfile-OneShot", isDirectory: true)
    static let workDir = FileManager.default.temporaryDirectory.appendingPathComponent("WordToPDF-Work", isDirectory: true)
    static let logFile = FileManager.default.urls(for: .libraryDirectory, in: .userDomainMask)[0]
        .appendingPathComponent("Logs/Word to PDF/engine.log")

    static var isInstalled: Bool {
        FileManager.default.isExecutableFile(atPath: soffice.path)
            && FileManager.default.isExecutableFile(atPath: python.path)
            && serverScript != nil
    }
}

/// One running `lo_server.py` process: LibreOffice kept warm behind a one-line-JSON protocol.
///
/// Requests are answered in order, one at a time. If the process dies or a request takes longer than
/// its timeout, every waiting request fails at once and the process is killed, so a stuck engine
/// can never freeze the app.
actor EngineServer {
    enum Failure: Error, Equatable {
        case crashed
        case timedOut
        case stopped
        case launch(String)
        /// The engine answered, but the document itself was refused (damaged, password-protected…).
        case remote(String)
    }

    struct Request: Encodable, Sendable {
        var id: Int
        var cmd: String
        var path: String?
        var range: String?
        var name: String?
        var format: String?
    }

    struct Response: Decodable, Sendable {
        var id: Int?
        var ok: Bool
        var error: String?
        var pages: Int?
        var soffice: Int?     // LibreOffice's own pid, reported by `ping`
    }

    private let process = Process()
    private let input = Pipe()
    private let output = Pipe()
    private var pending: [Int: CheckedContinuation<Response, Error>] = [:]
    private var buffer = Data()
    private var nextID = 1
    private(set) var isAlive = false
    private var sofficePID: pid_t?

    private static let pids = PIDRegistry()

    /// Starts the engine and waits until LibreOffice is connected and ready.
    static func launch(profile: URL) async throws -> EngineServer {
        guard EnginePaths.isInstalled, let script = EnginePaths.serverScript else {
            throw Failure.launch("The conversion engine is missing from the app. Reinstall Word to PDF.")
        }
        let server = EngineServer()
        try await server.start(script: script, profile: profile)
        do {
            // The server answers only once LibreOffice is up, so a first ping doubles as the ready signal.
            // (Generous: the first start of a freshly downloaded app can be slow while macOS checks it.)
            let ready = try await server.send("ping", timeout: .seconds(300))
            await server.trackLibreOffice(ready.soffice)
        } catch {
            await server.stop()
            if case let Failure.remote(message) = error { throw Failure.launch(message) }
            if case Failure.launch = error { throw error }
            throw Failure.launch("The conversion engine didn’t start. Quit and reopen Word to PDF.")
        }
        return server
    }

    /// Hard stop used when the app quits; closing the pipes also makes the server shut LibreOffice down.
    nonisolated static func killRunning() { pids.killAll() }

    // MARK: - Process

    private func start(script: URL, profile: URL) throws {
        let fm = FileManager.default
        try fm.createDirectory(at: profile, withIntermediateDirectories: true)
        try fm.createDirectory(at: EnginePaths.logFile.deletingLastPathComponent(), withIntermediateDirectories: true)
        if let size = (try? fm.attributesOfItem(atPath: EnginePaths.logFile.path))?[.size] as? Int, size > 1_000_000 {
            try? fm.removeItem(at: EnginePaths.logFile)
        }
        if !fm.fileExists(atPath: EnginePaths.logFile.path) { fm.createFile(atPath: EnginePaths.logFile.path, contents: nil) }
        let log = try? FileHandle(forWritingTo: EnginePaths.logFile)
        _ = try? log?.seekToEnd()

        var environment = ProcessInfo.processInfo.environment
        environment["PATH"] = "/usr/bin:/bin:/usr/sbin:/sbin"
        environment["PYTHONDONTWRITEBYTECODE"] = "1"   // never write __pycache__ into the signed bundle
        environment["LANG"] = environment["LANG"] ?? "en_US.UTF-8"

        process.executableURL = EnginePaths.python
        process.arguments = [script.path, EnginePaths.soffice.path, profile.path]
        process.environment = environment
        process.standardInput = input
        process.standardOutput = output
        process.standardError = log ?? FileHandle.nullDevice

        // Output arrives on a background thread; an AsyncStream keeps the chunks in order.
        let (chunks, continuation) = AsyncStream<Data>.makeStream()
        output.fileHandleForReading.readabilityHandler = { handle in
            let data = handle.availableData
            if data.isEmpty { handle.readabilityHandler = nil; continuation.finish() } else { continuation.yield(data) }
        }
        process.terminationHandler = { [weak self] _ in
            // Give the last bytes of output (a startup error, say) time to be read before declaring a crash.
            Task { try? await Task.sleep(for: .seconds(1)); await self?.processEnded() }
        }

        signal(SIGPIPE, SIG_IGN)
        do { try process.run() } catch { throw Failure.launch("Couldn’t start the engine (\(error.localizedDescription))") }
        isAlive = true
        Self.pids.add(process.processIdentifier)

        Task { [weak self] in
            for await data in chunks { await self?.ingest(data) }
            await self?.processEnded()      // the pipe closed: everything that was said has been read
        }
    }

    func trackLibreOffice(_ pid: Int?) {
        guard let pid else { return }
        sofficePID = pid_t(pid)
        Self.pids.add(pid_t(pid))
    }

    /// LibreOffice is the python server's child, so killing the server alone can leave it running.
    private func killLibreOffice() {
        guard let pid = sofficePID else { return }
        kill(pid, SIGKILL)
        Self.pids.remove(pid)
        sofficePID = nil
    }

    func stop() async {
        guard process.isRunning else { isAlive = false; return }
        isAlive = false
        try? input.fileHandleForWriting.close()          // EOF: the server shuts LibreOffice down and exits
        for _ in 0..<40 where process.isRunning { try? await Task.sleep(for: .milliseconds(100)) }
        if process.isRunning {
            process.terminate()                          // SIGTERM: the server cleans up on this too
            for _ in 0..<20 where process.isRunning { try? await Task.sleep(for: .milliseconds(100)) }
        }
        if process.isRunning { kill(process.processIdentifier, SIGKILL) }
        killLibreOffice()
        Self.pids.remove(process.processIdentifier)
        failAll(.stopped)
    }

    private func processEnded() {
        isAlive = false
        Self.pids.remove(process.processIdentifier)
        killLibreOffice()
        failAll(.crashed)
    }

    // MARK: - Requests

    @discardableResult
    func send(_ command: String, path: String? = nil, range: String? = nil, name: String? = nil, format: String? = nil, timeout: Duration) async throws -> Response {
        guard isAlive else { throw Failure.stopped }
        let id = nextID
        nextID += 1
        var line = try JSONEncoder().encode(Request(id: id, cmd: command, path: path, range: range, name: name, format: format))
        line.append(0x0A)

        let response: Response = try await withCheckedThrowingContinuation { continuation in
            pending[id] = continuation
            do {
                try input.fileHandleForWriting.write(contentsOf: line)
            } catch {
                pending[id] = nil
                continuation.resume(throwing: Failure.crashed)
                return
            }
            Task { [self] in
                try? await Task.sleep(for: timeout)
                expire(id)
            }
        }
        if !response.ok { throw Failure.remote(response.error ?? "The engine reported an unknown error") }
        return response
    }

    private func ingest(_ data: Data) {
        buffer.append(data)
        while let newline = buffer.firstIndex(of: 0x0A) {
            let line = buffer.subdata(in: buffer.startIndex..<newline)
            buffer.removeSubrange(buffer.startIndex...newline)
            guard let response = try? JSONDecoder().decode(Response.self, from: line),
                  let id = response.id else { continue }
            if id == 0 {   // an unsolicited startup failure from the server
                failAll(.launch(response.error ?? "The engine failed to start"))
            } else {
                pending.removeValue(forKey: id)?.resume(returning: response)
            }
        }
    }

    /// A request outlived its timeout: the engine is stuck, so kill it rather than wait.
    private func expire(_ id: Int) {
        guard let continuation = pending.removeValue(forKey: id) else { return }
        continuation.resume(throwing: Failure.timedOut)
        isAlive = false
        process.terminate()
        killLibreOffice()                      // a stuck server can't clean up after itself
        let pid = process.processIdentifier
        Task { try? await Task.sleep(for: .seconds(2)); if process.isRunning { kill(pid, SIGKILL) } }
    }

    private func failAll(_ failure: Failure) {
        let waiting = pending
        pending = [:]
        for (_, continuation) in waiting { continuation.resume(throwing: failure) }
    }
}

/// The pids of running engine processes, so the app can kill them synchronously as it quits.
private final class PIDRegistry: @unchecked Sendable {
    private let lock = NSLock()
    private var pids: Set<pid_t> = []

    func add(_ pid: pid_t) { lock.lock(); pids.insert(pid); lock.unlock() }
    func remove(_ pid: pid_t) { lock.lock(); pids.remove(pid); lock.unlock() }
    func killAll() {
        lock.lock(); let all = pids; lock.unlock()
        for pid in all { kill(pid, SIGTERM) }
    }
}
