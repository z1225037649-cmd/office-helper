using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;

internal static class Program {
    [STAThread] private static void Main(string[] args) {
        bool snapshot = args.Length == 2 && args[0] == "--snapshot";
        bool created;
        using (var mutex = new Mutex(true, "Local\\OfficeHelperWpsPortable-" + WindowsIdentity.GetCurrent().User.Value + (snapshot ? "-snapshot" : ""), out created)) {
            if (!created) { MessageBox.Show("小帮手已经在运行，请从任务栏打开它。", "办公小帮手"); return; }
            Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new HelperWindow(snapshot ? args[1] : null));
        }
    }
}
internal interface IServerProcess : IDisposable {
    bool HasExited { get; }
    void RequestStop();
    bool WaitForExit(int milliseconds);
    void Kill();
}
internal sealed class ServerProcess : IServerProcess {
    internal readonly Process Process;
    private bool started;
    internal ServerProcess(ProcessStartInfo info) { Process = new Process { StartInfo = info, EnableRaisingEvents = true }; }
    internal void Start() { started = Process.Start(); if (!started) throw new Exception("SERVER_START_FAILED"); }
    public bool HasExited { get { return !started || Process.HasExited; } }
    public void RequestStop() { try { Process.StandardInput.WriteLine("stop"); } finally { Process.StandardInput.Close(); } }
    public bool WaitForExit(int milliseconds) { return Process.WaitForExit(milliseconds); }
    public void Kill() { Process.Kill(); }
    public void Dispose() { Process.Dispose(); }
}
internal sealed class ControllerFailure : Exception {
    internal readonly Dictionary<string, object> Result;
    internal ControllerFailure(string message, Dictionary<string, object> result) : base(message) { Result = result; }
}
internal sealed class HelperWindow : Form {
    private readonly string root = AppDomain.CurrentDomain.BaseDirectory;
    private readonly JavaScriptSerializer json = new JavaScriptSerializer();
    private readonly Button start = new Button { Text = "开始使用", Dock = DockStyle.Fill };
    private readonly Button openWps = new Button { Text = "打开 WPS", Dock = DockStyle.Fill };
    private readonly Button openFiles = new Button { Text = "本机文件工具", Dock = DockStyle.Fill };
    private readonly Button stop = new Button { Text = "停止并清理挂载", Dock = DockStyle.Fill };
    private readonly Label status = new Label { Text = "正在检查 WPS…", AutoSize = true, MaximumSize = new Size(560, 0) };
    private readonly ProgressBar progress = new ProgressBar { Dock = DockStyle.Fill, Height = 8, Visible = false, Style = ProgressBarStyle.Marquee };
    private IServerProcess server;
    private bool busy, closing, running, mounted, cleanupPending, localOfficeCleanupPending, mountCleanupConfirmed;
    private string lastServerError = "";
    internal HelperWindow(string snapshotPath) {
        Text = "办公小帮手 · WPS 便携版"; Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        Font = new Font("Microsoft YaHei UI", 11F); BackColor = Color.FromArgb(247, 249, 247);
        StartPosition = FormStartPosition.CenterScreen; AutoScaleMode = AutoScaleMode.Dpi;
        ClientSize = new Size(660, 490); MinimumSize = new Size(660, 490);
        var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(28), ColumnCount = 1, RowCount = 7 };
        layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        foreach (int height in new int[] { 60, 48, 54, 14, 80, 48 }) layout.RowStyles.Add(new RowStyle(SizeType.Absolute, height));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        layout.Controls.Add(new Label { Text = "办公轻松一点", Font = new Font(Font.FontFamily, 24, FontStyle.Bold), AutoSize = true }, 0, 0);
        layout.Controls.Add(new Label { Text = "WPS 文字与表格 · 本机离线文件工具", AutoSize = true }, 0, 1);
        start.BackColor = Color.FromArgb(35, 102, 83); start.ForeColor = Color.White; start.FlatStyle = FlatStyle.Flat;
        layout.Controls.Add(start, 0, 2); layout.Controls.Add(progress, 0, 3); layout.Controls.Add(status, 0, 4);
        var buttons = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1 };
        for (int i = 0; i < 3; i++) buttons.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33F));
        buttons.Controls.Add(openWps); buttons.Controls.Add(openFiles); buttons.Controls.Add(stop); layout.Controls.Add(buttons, 0, 5);
        layout.Controls.Add(new Label { Text = "保持此窗口运行，在 WPS 小帮手功能区打开侧栏。\n首次挂载后，请保存文件并重新打开 WPS。关闭窗口会停止服务并清理挂载。", AutoSize = true, MaximumSize = new Size(590, 0), Margin = new Padding(0, 16, 0, 0) }, 0, 6);
        Controls.Add(layout);
        start.Click += async (s, e) => await StartHelper();
        openWps.Click += async (s, e) => { SetBusy(true); try { await Controller("OpenWps"); } catch (Exception ex) { status.Text = Explain(ex.Message); } finally { SetBusy(false); } };
        openFiles.Click += async (s, e) => await OpenFiles();
        stop.Click += async (s, e) => { SetBusy(true); try { status.Text = await StopAndClean(); } catch (Exception ex) { status.Text = Explain(ex.Message); } finally { SetBusy(false); } };
        FormClosing += async (s, e) => {
            if (closing) return; e.Cancel = true;
            if (busy) { status.Text = "正在完成操作，请稍候再关闭。"; return; }
            SetBusy(true);
            try { await StopAndClean(); closing = true; Close(); } catch (Exception ex) {
                status.Text = Explain(ex.Message);
                if (CanCloseWithRetainedTasks() && MessageBox.Show(this,
                    "本机服务和助手挂载已停止，仍有无法安全回收的 WPS 临时副本。恢复记录将保留，不能视为清理完成。\n\n是否保留记录并退出？下次启动仍会检查这些记录。",
                    "保留待清理记录", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes) { closing = true; Close(); }
            } finally { SetBusy(false); }
        };
        Shown += async (s, e) => {
            if (snapshotPath != null) {
                status.Text = "已找到 WPS，点击开始使用。";
                using (var bitmap = new Bitmap(Width, Height)) { DrawToBitmap(bitmap, new Rectangle(0, 0, Width, Height)); bitmap.Save(snapshotPath); }
                closing = true; Close(); return;
            }
            SetBusy(true);
            try { var info = await Controller("Inspect"); ApplyMountState(info); await RecoverLocalTasks(); status.Text = cleanupPending ? "检测到挂载记录，可先停止并清理挂载，再重新开始；也可使用本机文件工具。" : "点击开始使用挂载 WPS，或打开本机文件工具。"; }
            catch (ControllerFailure ex) { ApplyMountState(ex.Result); status.Text = Explain(ex.Message); }
            catch (Exception ex) { status.Text = Explain(ex.Message); } finally { SetBusy(false); }
        };
    }

    private static Dictionary<string, object> GetObject(Dictionary<string, object> source, string name) { object value; return source != null && source.TryGetValue(name, out value) ? value as Dictionary<string, object> : null; }
    private static bool Boolean(Dictionary<string, object> source, string name) { object value; return source != null && source.TryGetValue(name, out value) && value is bool && (bool)value; }
    private static string TextValue(Dictionary<string, object> source, string name) { object value; return source != null && source.TryGetValue(name, out value) && value != null ? Convert.ToString(value) : ""; }
    private void SetBusy(bool value) { busy = value; progress.Visible = value; UpdateButtons(); }
    private void ApplyMountState(Dictionary<string, object> info) { if (Boolean(info, "ownershipKnown")) { mounted = Boolean(info, "mounted"); cleanupPending = Boolean(info, "cleanupPending"); } }
    private void UpdateButtons() { start.Enabled = !busy && !mounted; openFiles.Enabled = !busy; openWps.Enabled = !busy; stop.Enabled = !busy && (server != null || running || mounted || cleanupPending || localOfficeCleanupPending); }
    private bool CanCloseWithRetainedTasks() { return mountCleanupConfirmed && localOfficeCleanupPending && server == null && !running && !mounted && !cleanupPending; }
    private async Task StartHelper() {
        SetBusy(true);
        string problem = null;
        bool prepareInvoked = false;
        bool rollbackRequired = false;
        try {
            await StopServer();
            // Re-read ownership immediately before Prepare. The window's
            // initial inspection can be stale, and Prepare persists its
            // receipt before it starts changing the shared WPS file.
            var beforePrepare = await Controller("Inspect");
            ApplyMountState(beforePrepare);
            prepareInvoked = true;
            var prepared = await Controller("Prepare"); mounted = true; cleanupPending = true;
            rollbackRequired = true;
            await StartServer(TextValue(prepared, "configPath"));
            status.Text = "已启动。请在 WPS 小帮手功能区打开侧栏。";
        } catch (Exception ex) {
            problem = ex.Message;
        }
        // A controller can persist ownership and then crash, emit invalid
        // JSON, or be terminated before the caller receives its result.
        // Inspect the receipt after every attempted Prepare so we clean up
        // only state that actually exists. If inspection itself fails,
        // retain a visible pending state and leave the receipt for a safe
        // retry instead of guessing that no mutation happened.
        if (problem != null && prepareInvoked) {
            try {
                var afterPrepare = await Controller("Inspect");
                ApplyMountState(afterPrepare);
                rollbackRequired = Boolean(afterPrepare, "mounted") || Boolean(afterPrepare, "cleanupPending");
            } catch (ControllerFailure inspect) {
                ApplyMountState(inspect.Result);
                rollbackRequired = Boolean(inspect.Result, "mounted") || Boolean(inspect.Result, "cleanupPending");
                if (!rollbackRequired) cleanupPending = true;
                problem += "\n" + (rollbackRequired ? inspect.Message : "CLEANUP_PENDING: " + inspect.Message);
            } catch (Exception inspect) {
                cleanupPending = true;
                rollbackRequired = false;
                problem += "\nCLEANUP_PENDING: " + inspect.Message;
            }
        }
        if (problem != null) {
            if (rollbackRequired) {
                try { await StopAndClean(); } catch (Exception cleanup) { problem += "\n" + cleanup.Message; }
            }
            status.Text = Explain(problem);
        }
        SetBusy(false);
    }
    private async Task OpenFiles() {
        SetBusy(true);
        bool launchFailed = false;
        try {
            string problem = null;
            try {
                if (!running) { await StopServer(); launchFailed = true; await StartServer("--files"); launchFailed = false; }
                Process.Start(new ProcessStartInfo("http://127.0.0.1:18765/?host=files") { UseShellExecute = true });
                status.Text = "本机文件工具已打开。";
            } catch (Exception ex) { problem = ex.Message; }
            if (problem != null) {
                if (launchFailed) { try { await StopServer(); } catch (Exception cleanup) { problem += "\n" + cleanup.Message; } }
                status.Text = Explain(problem);
            }
        } finally { SetBusy(false); }
    }
    private async Task<string> StopAndClean() {
        mountCleanupConfirmed = false;
        await StopServer();
        string message = "已停止服务并清理挂载。";
        try { await Controller("Remove"); mounted = false; cleanupPending = false; }
        catch (ControllerFailure ex) {
            ApplyMountState(ex.Result);
            if (Boolean(ex.Result, "ownershipKnown") && !cleanupPending && ex.Message.StartsWith("OWNERSHIP_CONFLICT", StringComparison.Ordinal)) {
                message = "本机服务已停止。WPS 同名挂载归属检查未通过，已保留现有配置；仍可打开本机文件工具。";
            }
            else throw;
        }
        mountCleanupConfirmed = !mounted && !cleanupPending;
        await RecoverLocalTasks();
        return message;
    }
    private async Task RecoverLocalTasks() {
        localOfficeCleanupPending = true;
        if (status != null) status.Text = "正在核对 WPS 临时副本，请稍候…";
        await Task.Run(() => {
            var info = new ProcessStartInfo(Path.Combine(root, "runtime\\node.exe"), "\"" + Path.Combine(root, "app\\server.mjs") + "\" --recover-only");
            info.UseShellExecute = false; info.CreateNoWindow = true; info.RedirectStandardOutput = true; info.RedirectStandardError = true; info.StandardOutputEncoding = Encoding.UTF8; info.StandardErrorEncoding = Encoding.UTF8; info.WorkingDirectory = root;
            using (var process = Process.Start(info)) {
                var output = process.StandardOutput.ReadToEndAsync(); var errors = process.StandardError.ReadToEndAsync();
                // Each identity probe has its own deadline. Wait for the finite
                // scan to finish instead of killing its host mid-probe and
                // potentially leaving an unobserved PowerShell child behind.
                process.WaitForExit();
                Task.WaitAll(output, errors);
                Dictionary<string, object> result;
                try { result = json.Deserialize<Dictionary<string, object>>(output.Result.Trim()); }
                catch { throw new Exception("LOCAL_OFFICE_CLEANUP_PENDING: invalid recovery result"); }
                object pending;
                if (process.ExitCode != 0 || !Boolean(result, "recovered") || !result.TryGetValue("pendingCount", out pending) || !(pending is int) || (int)pending != 0)
                    throw new Exception("LOCAL_OFFICE_CLEANUP_PENDING");
            }
        });
        localOfficeCleanupPending = false;
    }
    internal static ProcessStartInfo CreateControllerStartInfo(string packageRoot, string action) {
        var info = new ProcessStartInfo(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "WindowsPowerShell\\v1.0\\powershell.exe"));
        // Limit the policy override to this child process; no machine or user setting is changed.
        info.Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File \"" + Path.Combine(packageRoot, "app\\controller.ps1") + "\" -Action " + action;
        info.UseShellExecute = false; info.CreateNoWindow = true; info.RedirectStandardOutput = true; info.RedirectStandardError = true; info.StandardOutputEncoding = Encoding.UTF8; info.StandardErrorEncoding = Encoding.UTF8; info.WorkingDirectory = packageRoot;
        info.EnvironmentVariables["PSModulePath"] = Path.Combine(Path.GetDirectoryName(info.FileName), "Modules");
        return info;
    }
    private Task<Dictionary<string, object>> Controller(string action) {
        return Task.Run(() => {
            using (var process = Process.Start(CreateControllerStartInfo(root, action))) {
                var output = process.StandardOutput.ReadToEndAsync(); var errors = process.StandardError.ReadToEndAsync();
                process.WaitForExit(); Task.WaitAll(output, errors);
                Dictionary<string, object> result;
                try { result = json.Deserialize<Dictionary<string, object>>(output.Result.Trim()); } catch { throw new Exception("CONFIG_FAILED: " + errors.Result.Trim()); }
                if (process.ExitCode != 0 || !Boolean(result, "ok")) throw new ControllerFailure(TextValue(result, "error"), result);
                return result;
            }
        });
    }

    private async Task StartServer(string config) {
        var ready = new TaskCompletionSource<bool>(); lastServerError = "";
        var info = new ProcessStartInfo(Path.Combine(root, "runtime\\node.exe"), "\"" + Path.Combine(root, "app\\server.mjs") + "\" \"" + config + "\"");
        info.UseShellExecute = false; info.CreateNoWindow = true; info.RedirectStandardInput = true; info.RedirectStandardOutput = true; info.RedirectStandardError = true; info.StandardOutputEncoding = Encoding.UTF8; info.StandardErrorEncoding = Encoding.UTF8; info.WorkingDirectory = root;
        var launching = new ServerProcess(info); server = launching; var process = launching.Process;
        process.OutputDataReceived += (s, e) => { if (e.Data != null && e.Data.Contains("\"ready\":true")) ready.TrySetResult(true); };
        process.ErrorDataReceived += (s, e) => { if (e.Data != null) lastServerError = e.Data; };
        process.Exited += (s, e) => {
            ready.TrySetException(new Exception(lastServerError.Length > 0 ? lastServerError : "SERVER_STOPPED"));
            if (closing || IsDisposed || Disposing || !IsHandleCreated) return;
            try {
                BeginInvoke(new Action(() => {
                    if (closing || IsDisposed || Disposing) return;
                    if (Object.ReferenceEquals(server, launching)) {
                        running = false;
                        status.Text = mounted ? "连接服务已停止，请先停止并清理挂载，再重新开始。" : "连接服务已停止，请点击“开始使用”重试。";
                        UpdateButtons();
                    }
                }));
            } catch (InvalidOperationException) { }
        };
        launching.Start(); process.BeginOutputReadLine(); process.BeginErrorReadLine();
        if (await Task.WhenAny(ready.Task, Task.Delay(20000)) != ready.Task) throw new Exception("SERVER_TIMEOUT");
        await ready.Task;
        // Complete the running transition here, on the UI continuation. A
        // child may report ready and exit before the caller resumes; checking
        // both sides of the assignment prevents a false running state.
        if (launching.HasExited) {
            running = false;
            throw new Exception(lastServerError.Length > 0 ? lastServerError : "SERVER_STOPPED");
        }
        running = true;
        if (launching.HasExited) {
            running = false;
            throw new Exception(lastServerError.Length > 0 ? lastServerError : "SERVER_STOPPED");
        }
    }
    private async Task StopServer() {
        var owned = server;
        if (owned == null) { running = false; return; }
        await Task.Run(() => StopOwnedServer(owned));
        // Keep the owned handle available for retry until termination is confirmed.
        if (Object.ReferenceEquals(server, owned)) { server = null; running = false; }
        owned.Dispose();
    }
    internal static void StopOwnedServer(IServerProcess owned) {
        try {
            if (owned.HasExited) return;
            try { owned.RequestStop(); } catch (IOException) { } catch (InvalidOperationException) { }
            // A local-office conversion may be finishing its own 120 second
            // child-process deadline and temp-file cleanup. Give it a little
            // room to return before asking Windows to kill the server.
            if (!owned.WaitForExit(150000)) {
                try { owned.Kill(); } catch { if (!owned.HasExited) throw; }
                if (!owned.WaitForExit(5000)) throw new Exception("The owned service did not exit after termination was requested.");
            }
            if (!owned.HasExited) throw new Exception("The owned service is still running.");
        } catch (Exception ex) { throw new Exception("SERVER_STOP_FAILED: " + ex.Message, ex); }
    }
    private static string Explain(string value) {
        // A stale/live child process changes the safety of every other retry
        // path, so surface this outcome even when an earlier operation also failed.
        if (value.Contains("SERVER_STOP_FAILED")) return "本机服务尚未确认停止，已保留进程记录。请再次点击“停止并清理挂载”重试。";
        if (value.Contains("LOCAL_OFFICE_CLEANUP_PENDING")) return "WPS 临时副本尚未确认回收，已保留恢复记录。请检查助手打开的 WPS 副本窗口，关闭后再次点击“停止并清理挂载”。无法确认归属的记录会保留，不能视为清理完成。";
        if (value.Contains("CLEANUP_PENDING")) return "本次挂载状态尚未确认，已保留恢复记录。请点击“停止并清理挂载”重试；仍未完成时，请保留启动器目录以便恢复。";
        if (value.Contains("PORT_IN_USE")) return "本机端口正在使用，请关闭另一份助手后重试。";
        if (value.Contains("WPS_NOT_FOUND")) return "未找到 WPS，仍可使用本机文件工具。";
        if (value.Contains("OWNERSHIP")) return "挂载记录与 WPS 配置不一致，已保留现有配置，请检查后重试。";
        if (value.Contains("WPS_CONFIG_CHANGED")) return "WPS 配置刚被其他程序更新，已保留最新配置，请重试。";
        return "操作未完成，请重试。\n" + (value.Length > 240 ? value.Substring(0,240) : value);
    }
}
