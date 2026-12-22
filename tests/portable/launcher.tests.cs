using System;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

internal sealed class FakeServer : IServerProcess {
    internal bool Exited, PipeFails, KillFails, Killed, ExitOnWait = true, ExitAfterKill = true;
    internal int Stops, Waits, Kills, Disposes;
    public bool HasExited { get { return Exited; } }
    public void RequestStop() { Stops++; if (PipeFails) throw new IOException("closed stdin"); }
    public bool WaitForExit(int milliseconds) {
        if (milliseconds != (Killed ? 5000 : 150000)) throw new Exception("unexpected shutdown deadline");
        Waits++;
        if ((!Killed && ExitOnWait) || (Killed && ExitAfterKill)) Exited = true;
        return Exited;
    }
    public void Kill() { Kills++; if (KillFails) throw new InvalidOperationException("termination denied"); Killed = true; }
    public void Dispose() { Disposes++; }
}

internal static class LauncherLifecycleTests {
    private static readonly BindingFlags Private = BindingFlags.Instance | BindingFlags.NonPublic;
    private static int passed, assertions;
    private static string root;
    private static void Check(bool value, string message) { assertions++; if (!value) throw new Exception(message); }
    private static void Set(HelperWindow window, string name, object value) { typeof(HelperWindow).GetField(name, Private).SetValue(window, value); }
    private static object Get(HelperWindow window, string name) { return typeof(HelperWindow).GetField(name, Private).GetValue(window); }
    private static HelperWindow Window(FakeServer process) {
        // Run the actual async methods without constructing a desktop window.
        var window = (HelperWindow)FormatterServices.GetUninitializedObject(typeof(HelperWindow));
        GC.SuppressFinalize(window);
        Set(window, "root", root); Set(window, "json", new JavaScriptSerializer());
        Set(window, "server", process); Set(window, "running", process != null);
        return window;
    }
    private static HelperWindow StartWindow() {
        var window = new HelperWindow(null);
        Set(window, "root", root);
        Set(window, "mounted", false); Set(window, "cleanupPending", false);
        Set(window, "closing", false); Set(window, "busy", false);
        // No desktop message loop is running in this lifecycle harness. Keep
        // async controller continuations on the thread pool so the test can
        // synchronously wait for the real StartHelper state machine.
        SynchronizationContext.SetSynchronizationContext(null);
        typeof(Control).GetMethod("CreateHandle", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(window, null);
        return window;
    }
    private static Task Invoke(HelperWindow window, string method, params object[] args) { return (Task)typeof(HelperWindow).GetMethod(method, Private).Invoke(window, args); }
    private static void Stop(HelperWindow window) { Invoke(window, "StopServer").GetAwaiter().GetResult(); }
    private static void Start(HelperWindow window) {
        var task = Invoke(window, "StartHelper");
        if (!task.Wait(15000)) throw new Exception("StartHelper timed out; calls=" + Calls());
        task.GetAwaiter().GetResult();
    }
    private static string Clean(HelperWindow window) { return ((Task<string>)Invoke(window, "StopAndClean")).GetAwaiter().GetResult(); }
    private static void Fails(Action action, string code) {
        try { action(); } catch (Exception error) { Check(error.Message.Contains(code), "wrong failure: " + error.Message); return; }
        throw new Exception("expected " + code);
    }
    private static void Case(string name, Action action) { action(); passed++; Console.WriteLine("PASS: " + name); }
    private static void Mode(string mode) { File.WriteAllText(Path.Combine(root, "mode.txt"), mode); File.WriteAllText(Path.Combine(root, "calls.txt"), ""); }
    private static string Calls() { return File.ReadAllText(Path.Combine(root, "calls.txt")); }
    private static int Main(string[] args) {
        if (args.Length > 0 && args[0].EndsWith("server.mjs", StringComparison.OrdinalIgnoreCase)) {
            if (args.Length > 1 && args[1] == "--recover-only") {
                var fixtureRoot = Path.GetDirectoryName(Path.GetDirectoryName(args[0]));
                var pending = File.ReadAllText(Path.Combine(fixtureRoot, "mode.txt")) == "local-pending";
                Console.WriteLine(pending ? "{\"recovered\":true,\"pendingCount\":1}" : "{\"recovered\":true,\"pendingCount\":0}");
                return pending ? 28 : 0;
            }
            Console.WriteLine("{\"ready\":true}");
            Thread.Sleep(100);
            return 0;
        }
        root = args[0];
        try {
            Case("graceful shutdown confirms exit before releasing the owned process", () => {
                var process = new FakeServer(); var window = Window(process); Stop(window);
                Check(process.Stops == 1 && process.Waits == 1 && process.Kills == 0 && process.Disposes == 1, "graceful shutdown sequence changed");
                Check(Get(window, "server") == null && !(bool)Get(window, "running"), "exited process handle was retained");
                Stop(window); Check(process.Disposes == 1, "repeat stop disposed twice");
            });
            Case("a broken stdin still falls back to kill and waits for termination", () => {
                var process = new FakeServer { PipeFails = true, ExitOnWait = false }; var window = Window(process); Stop(window);
                Check(process.Stops == 1 && process.Kills == 1 && process.Waits == 2 && process.Exited && process.Disposes == 1, "broken pipe prevented confirmed termination");
            });
            Case("failed termination keeps the live handle and retries the same process", () => {
                var process = new FakeServer { ExitOnWait = false, KillFails = true }; var window = Window(process);
                Fails(() => Stop(window), "SERVER_STOP_FAILED");
                Check(Object.ReferenceEquals(Get(window, "server"), process) && (bool)Get(window, "running") && process.Disposes == 0, "failed stop discarded its process handle");
                process.KillFails = false; Stop(window);
                Check(process.Kills == 2 && process.Exited && process.Disposes == 1 && Get(window, "server") == null, "retry did not stop the original owned process");
            });
            Case("kill without observed exit remains pending until a later confirmed exit", () => {
                var process = new FakeServer { ExitOnWait = false, ExitAfterKill = false }; var window = Window(process);
                Fails(() => Stop(window), "SERVER_STOP_FAILED");
                Check(Object.ReferenceEquals(Get(window, "server"), process) && process.Disposes == 0 && process.Waits == 2, "unconfirmed termination was treated as stopped");
                process.Exited = true; Stop(window);
                Check(process.Stops == 1 && process.Kills == 1 && process.Disposes == 1 && Get(window, "server") == null, "later exit could not complete cleanup");
            });
            Case("already exited process is disposed without requesting another stop", () => {
                var process = new FakeServer { Exited = true }; var window = Window(process); Stop(window);
                Check(process.Stops == 0 && process.Kills == 0 && process.Waits == 0 && process.Disposes == 1, "already exited process was touched");
            });
            Case("files-only stop still checks mount ownership and reports foreign conflicts", () => {
                Mode("foreign"); var process = new FakeServer(); var window = Window(process); var message = Clean(window);
                Check(Calls() == "Remove", "files-only stop skipped the controller");
                Check(message.Contains("已保留现有配置") && !message.Contains("已停止服务并清理挂载"), "foreign conflict was reported as successful mount cleanup");
                Check(Get(window, "server") == null && !(bool)Get(window, "cleanupPending"), "foreign-only conflict trapped files cleanup");
                Check(process.Disposes == 1, "files-only server was not stopped");
            });
            Case("owned mount conflicts remain pending and cleanup can retry", () => {
                Mode("owned"); var window = Window(new FakeServer()); Set(window, "mounted", true); Set(window, "cleanupPending", true);
                Fails(() => Clean(window), "OWNERSHIP_CONFLICT");
                Check((bool)Get(window, "cleanupPending") && Calls() == "Remove", "owned conflict lost retry state");
                Mode("success"); Check(Clean(window) == "已停止服务并清理挂载。", "cleanup retry did not succeed");
                Check(!(bool)Get(window, "mounted") && !(bool)Get(window, "cleanupPending"), "successful cleanup left stale mount state");
            });
            Case("unknown ownership never authorizes skipping owned cleanup", () => {
                Mode("unknown"); var window = Window(null); Set(window, "mounted", true); Set(window, "cleanupPending", true);
                Fails(() => Clean(window), "OWNERSHIP_INVALID");
                Check((bool)Get(window, "mounted") && (bool)Get(window, "cleanupPending"), "unknown ownership discarded previous cleanup state");
            });
            Case("local Office pending cleanup remains visible after mount removal and can retry", () => {
                Mode("local-pending"); var window = Window(new FakeServer()); Set(window, "mounted", true);
                Fails(() => Clean(window), "LOCAL_OFFICE_CLEANUP_PENDING");
                Check(!(bool)Get(window, "mounted") && (bool)Get(window, "localOfficeCleanupPending"), "local cleanup lost its independent retry state");
                Mode("success"); Check(Clean(window) == "已停止服务并清理挂载。", "pending local cleanup retry failed");
                Check(!(bool)Get(window, "localOfficeCleanupPending"), "recovered local tasks left a stale pending state");
            });
            Case("local Office cleanup guidance does not claim service or mount removal", () => {
                var explain = typeof(HelperWindow).GetMethod("Explain", BindingFlags.Static | BindingFlags.NonPublic);
                var message = (string)explain.Invoke(null, new object[] { "LOCAL_OFFICE_CLEANUP_PENDING" });
                Check(message.Contains("临时副本尚未确认回收") && message.Contains("停止并清理挂载") && !message.Contains("挂载已停止"), "local cleanup uncertainty was reported as success");
            });
            Case("unknown retained tasks allow an explicit exit only after service and mount cleanup", () => {
                var window = Window(null); Set(window, "localOfficeCleanupPending", true); Set(window, "mountCleanupConfirmed", true);
                var canClose = typeof(HelperWindow).GetMethod("CanCloseWithRetainedTasks", Private);
                Check((bool)canClose.Invoke(window, null), "unknown tasks trapped an otherwise stopped launcher");
                Set(window, "mounted", true); Check(!(bool)canClose.Invoke(window, null), "owned mount still allowed retained-task exit");
                Set(window, "mounted", false); Set(window, "server", new FakeServer()); Check(!(bool)canClose.Invoke(window, null), "owned server still allowed retained-task exit");
            });
            Case("failed ownership inspection cannot reuse an earlier mount cleanup confirmation", () => {
                Mode("unknown"); var window = Window(null); Set(window, "localOfficeCleanupPending", true); Set(window, "mountCleanupConfirmed", true);
                Fails(() => Clean(window), "OWNERSHIP_INVALID");
                var canClose = typeof(HelperWindow).GetMethod("CanCloseWithRetainedTasks", Private);
                Check(!(bool)Get(window, "mountCleanupConfirmed") && !(bool)canClose.Invoke(window, null), "failed Remove allowed a false mount-cleaned exit");
            });
            Case("failed service stop does not remove a still-live server mount", () => {
                Mode("success"); var process = new FakeServer { ExitOnWait = false, KillFails = true }; var window = Window(process); Set(window, "cleanupPending", true);
                Fails(() => Clean(window), "SERVER_STOP_FAILED");
                Check(Calls() == "" && (bool)Get(window, "cleanupPending") && Object.ReferenceEquals(Get(window, "server"), process), "live service failure still removed mount ownership");
            });
            Case("unconfirmed service stop takes priority over an earlier preparation error", () => {
                var explain = typeof(HelperWindow).GetMethod("Explain", BindingFlags.Static | BindingFlags.NonPublic);
                var message = (string)explain.Invoke(null, new object[] { "PORT_IN_USE\nSERVER_STOP_FAILED: pending" });
                Check(message.Contains("本机服务尚未确认停止") && !message.Contains("端口正在使用"), "a preparation error hid the live service warning");
            });
            Case("invalid Prepare output is inspected and rolled back", () => {
                Mode("prepare-invalid"); var window = StartWindow(); Start(window);
                Check(Calls() == "InspectPrepareInspectRemove", "invalid Prepare output skipped post-failure ownership inspection");
                Check(!(bool)Get(window, "mounted") && !(bool)Get(window, "cleanupPending"), "invalid Prepare output left mount state active");
            });
            Case("unconfirmed mount cleanup has a clear retry instruction", () => {
                var explain = typeof(HelperWindow).GetMethod("Explain", BindingFlags.Static | BindingFlags.NonPublic);
                var message = (string)explain.Invoke(null, new object[] { "PORT_IN_USE\nCLEANUP_PENDING: inspect failed" });
                Check(message.Contains("挂载状态尚未确认") && message.Contains("停止并清理挂载") && !message.Contains("端口正在使用"), "cleanup uncertainty did not show the recovery instruction");
            });
            Case("Prepare crash is inspected and rolled back", () => {
                Mode("prepare-crash"); var window = StartWindow(); Start(window);
                Check(Calls() == "InspectPrepareInspectRemove", "Prepare crash skipped post-failure ownership inspection");
                Check(!(bool)Get(window, "mounted") && !(bool)Get(window, "cleanupPending"), "Prepare crash left mount state active");
            });
            Case("ready followed by immediate exit never becomes running", () => {
                var window = StartWindow();
                try { Invoke(window, "StartServer", "fixture").GetAwaiter().GetResult(); }
                catch (Exception error) { Check(error.Message.Contains("SERVER_STOPPED"), "wrong launch failure: " + error.Message); }
                Thread.Sleep(300); Application.DoEvents();
                Check(!(bool)Get(window, "running"), "ready then exit left a false running state (handle=" + window.IsHandleCreated + ")");
                if (Get(window, "server") != null) { Stop(window); }
                Check(Get(window, "server") == null, "exited launch handle could not be released safely");
            });
            Console.WriteLine("PASS: " + passed + " launcher lifecycle cases; " + assertions + " assertions"); return 0;
        } catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
