using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading;

namespace HeatDiag
{
    // The Asus ACPI driver (ATKACPI) behind MyASUS and Armoury Crate: asks the state of one device (DSTS), for example
    // of a fan. This class can only ask, it has no way to set anything.
    public static class AsusAcpi
    {
        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)] private static extern IntPtr CreateFileW(string name, uint access, uint share, IntPtr sec, uint disposition, uint flags, IntPtr template);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool DeviceIoControl(IntPtr h, uint code, byte[] input, int inLen, byte[] output, int outLen, out int returned, IntPtr overlapped);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr h);

        // The raw 32-bit answer, or -1 when there is no such driver or it does not answer.
        public static long Status(uint device)
        {
            IntPtr h = CreateFileW(@"\\.\ATKACPI", 0xC0000000, 3, IntPtr.Zero, 3, 0x80, IntPtr.Zero);
            if (h == new IntPtr(-1)) return -1;
            try
            {
                byte[] q = new byte[16], a = new byte[16];
                BitConverter.GetBytes(0x53545344u).CopyTo(q, 0);   // DSTS
                BitConverter.GetBytes(8u).CopyTo(q, 4);            // bytes of arguments
                BitConverter.GetBytes(device).CopyTo(q, 8);
                int n;
                if (!DeviceIoControl(h, 0x0022240C, q, q.Length, a, a.Length, out n, IntPtr.Zero)) return -1;
                return BitConverter.ToUInt32(a, 0);
            }
            finally { CloseHandle(h); }
        }
    }

    public class Series
    {
        public string[] Names = new string[0];
        public double[] Values = new double[0];
    }

    // Every process from the system's own table, for a laptop whose "Process" performance counters are broken: the same
    // numbers under the same names (percent of one core, bytes a second, private memory), no administrator rights needed.
    // Two Collect() calls make one reading. Only 64-bit Windows: the offsets below are of its SYSTEM_PROCESS_INFORMATION.
    public sealed class ProcTable
    {
        [DllImport("ntdll.dll")] private static extern int NtQuerySystemInformation(int cls, IntPtr buf, int len, out int need);

        private sealed class Row { public string Name; public long Pid, Created, Cpu, Read, Write, Mem; }
        private Dictionary<string, Row> last;
        private long lastAt;
        private int size = 1 << 20;
        private readonly Dictionary<string, Series> now = new Dictionary<string, Series>(StringComparer.OrdinalIgnoreCase);

        private List<Row> Table()
        {
            if (IntPtr.Size != 8) return null;
            for (int attempt = 0; attempt < 5; attempt++)
            {
                IntPtr buf = Marshal.AllocHGlobal(size);
                try
                {
                    int need;
                    int r = NtQuerySystemInformation(5, buf, size, out need);          // SystemProcessInformation
                    if (r == unchecked((int)0xC0000004)) { size = Math.Max(size * 2, need + (1 << 18)); continue; }
                    if (r != 0) return null;
                    List<Row> rows = new List<Row>();
                    long at = 0;
                    while (true)
                    {
                        IntPtr p = new IntPtr(buf.ToInt64() + at);
                        Row w = new Row();
                        w.Mem = Marshal.ReadInt64(p, 8);
                        w.Created = Marshal.ReadInt64(p, 32);
                        w.Cpu = Marshal.ReadInt64(p, 40) + Marshal.ReadInt64(p, 48);   // user + kernel, 100 ns
                        w.Pid = Marshal.ReadInt64(p, 80);
                        w.Read = Marshal.ReadInt64(p, 232);
                        w.Write = Marshal.ReadInt64(p, 240);
                        int chars = Marshal.ReadInt16(p, 56) / 2;
                        IntPtr name = Marshal.ReadIntPtr(p, 64);
                        w.Name = name != IntPtr.Zero && chars > 0 ? Marshal.PtrToStringUni(name, chars) : (w.Pid == 0 ? "Idle" : "pid" + w.Pid);
                        if (w.Name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) w.Name = w.Name.Substring(0, w.Name.Length - 4);
                        rows.Add(w);
                        int next = Marshal.ReadInt32(p, 0);
                        if (next == 0) break;
                        at += next;
                    }
                    return rows;
                }
                finally { Marshal.FreeHGlobal(buf); }
            }
            return null;
        }

        public bool Collect()
        {
            List<Row> rows = Table();
            long at = System.Diagnostics.Stopwatch.GetTimestamp();
            now.Clear();
            if (rows == null) { last = null; return false; }
            double sec = last == null ? 0 : (at - lastAt) / (double)System.Diagnostics.Stopwatch.Frequency;
            int n = rows.Count;
            string[] names = new string[n];
            double[] cpu = new double[n], io = new double[n], wr = new double[n], mem = new double[n], id = new double[n];
            Dictionary<string, Row> cur = new Dictionary<string, Row>();
            for (int i = 0; i < n; i++)
            {
                Row w = rows[i], o;
                string key = w.Pid + "/" + w.Created;                                  // process numbers are used again
                names[i] = w.Name; mem[i] = w.Mem; id[i] = w.Pid;
                cpu[i] = io[i] = wr[i] = double.NaN;
                if (sec > 0)
                {
                    if (!last.TryGetValue(key, out o)) o = new Row();                  // started since the last reading
                    cpu[i] = Math.Max(0, (w.Cpu - o.Cpu) / 1e5 / sec);
                    wr[i] = Math.Max(0, (w.Write - o.Write) / sec);
                    io[i] = wr[i] + Math.Max(0, (w.Read - o.Read) / sec);
                }
                cur[key] = w;
            }
            last = cur; lastAt = at;
            Put("ProcCpu", names, cpu); Put("ProcIo", names, io); Put("ProcWr", names, wr); Put("ProcMem", names, mem); Put("ProcId", names, id);
            return true;
        }

        private void Put(string key, string[] names, double[] values) { Series s = new Series(); s.Names = names; s.Values = values; now[key] = s; }

        // The same keys as the monitor's counters: ProcCpu, ProcIo, ProcWr, ProcMem, ProcId
        public Series Read(string key) { Series s; return now.TryGetValue(key, out s) ? s : new Series(); }
    }

    public sealed class PdhSampler : IDisposable
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct FmtValue { public uint CStatus; public double Value; }

        [StructLayout(LayoutKind.Sequential)]
        private struct FmtItem { public IntPtr Name; public FmtValue Value; }

        [DllImport("pdh.dll", CharSet = CharSet.Unicode)]
        private static extern uint PdhOpenQueryW(string source, IntPtr user, out IntPtr query);
        [DllImport("pdh.dll", CharSet = CharSet.Unicode)]
        private static extern uint PdhAddEnglishCounterW(IntPtr query, string path, IntPtr user, out IntPtr counter);
        [DllImport("pdh.dll")]
        private static extern uint PdhCollectQueryData(IntPtr query);
        [DllImport("pdh.dll", CharSet = CharSet.Unicode)]
        private static extern uint PdhGetFormattedCounterArrayW(IntPtr counter, uint format, ref uint size, out uint count, IntPtr buffer);
        [DllImport("pdh.dll")]
        private static extern uint PdhCloseQuery(IntPtr query);

        private const uint FmtDoubleNoCap = 0x00000200 | 0x00008000; // PDH_FMT_DOUBLE | PDH_FMT_NOCAP100
        private const uint MoreData = 0x800007D2;                     // PDH_MORE_DATA

        private IntPtr query;
        private readonly Dictionary<string, IntPtr> counters = new Dictionary<string, IntPtr>(StringComparer.OrdinalIgnoreCase);

        public PdhSampler()
        {
            uint r = PdhOpenQueryW(null, IntPtr.Zero, out query);
            if (r != 0) throw new InvalidOperationException("PdhOpenQuery failed: 0x" + r.ToString("X8"));
        }

        public bool Add(string path)
        {
            IntPtr c;
            if (PdhAddEnglishCounterW(query, path, IntPtr.Zero, out c) != 0) return false;
            counters[path] = c;
            return true;
        }

        public bool Has(string path) { return counters.ContainsKey(path); }

        public uint Collect() { return PdhCollectQueryData(query); }

        // Instances in PDH order (names can repeat, e.g. several "chrome").
        // Invalid values come back as NaN so arrays of one object stay aligned.
        public Series Read(string path)
        {
            Series s = new Series();
            IntPtr c;
            if (!counters.TryGetValue(path, out c)) return s;
            uint size = 0, count;
            uint r = PdhGetFormattedCounterArrayW(c, FmtDoubleNoCap, ref size, out count, IntPtr.Zero);
            if (r != MoreData || size == 0) return s;
            IntPtr buf = Marshal.AllocHGlobal((int)size);
            try
            {
                r = PdhGetFormattedCounterArrayW(c, FmtDoubleNoCap, ref size, out count, buf);
                if (r != 0) return s;
                int step = Marshal.SizeOf(typeof(FmtItem));
                s.Names = new string[count];
                s.Values = new double[count];
                for (int i = 0; i < (int)count; i++)
                {
                    FmtItem it = (FmtItem)Marshal.PtrToStructure(new IntPtr(buf.ToInt64() + (long)i * step), typeof(FmtItem));
                    s.Names[i] = Marshal.PtrToStringUni(it.Name);
                    s.Values[i] = (it.Value.CStatus == 0 || it.Value.CStatus == 1) ? it.Value.Value : double.NaN;
                }
            }
            finally { Marshal.FreeHGlobal(buf); }
            return s;
        }

        public void Dispose()
        {
            if (query != IntPtr.Zero) { PdhCloseQuery(query); query = IntPtr.Zero; }
        }
    }

    public static class Native
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct LastInputInfo { public uint Size; public uint Time; }

        [DllImport("user32.dll")]
        private static extern bool GetLastInputInfo(ref LastInputInfo info);
        [DllImport("kernel32.dll")]
        private static extern uint SetThreadExecutionState(uint flags);

        // Seconds since the last keyboard / mouse input in this session, -1 if unknown.
        public static double IdleSeconds()
        {
            LastInputInfo li = new LastInputInfo();
            li.Size = (uint)Marshal.SizeOf(typeof(LastInputInfo));
            if (!GetLastInputInfo(ref li)) return -1;
            return unchecked((uint)Environment.TickCount - li.Time) / 1000.0;
        }

        // Keep the system (not the display) awake while sampling; cleared when the process exits.
        public static void KeepAwake(bool on)
        {
            SetThreadExecutionState(on ? 0x80000001u : 0x80000000u); // ES_CONTINUOUS | ES_SYSTEM_REQUIRED
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ThrottleState { public uint Version; public uint ControlMask; public uint StateMask; }
        [DllImport("kernel32.dll")]
        private static extern bool SetProcessInformation(IntPtr process, int infoClass, ref ThrottleState info, uint size);
        [DllImport("kernel32.dll")]
        private static extern bool SetThreadInformation(IntPtr thread, int infoClass, ref ThrottleState info, uint size);
        [DllImport("kernel32.dll")]
        private static extern IntPtr GetCurrentProcess();
        [DllImport("kernel32.dll")]
        private static extern IntPtr GetCurrentThread();

        // Opt out of Windows power throttling (EcoQoS). A minimized or hidden console is otherwise
        // run on efficiency clocks / E-cores, and the stress test would show throttling that is not there.
        public static bool NoPowerThrottling()
        {
            ThrottleState s = new ThrottleState(); s.Version = 1; s.ControlMask = 1; s.StateMask = 0; // EXECUTION_SPEED off
            try { return SetProcessInformation(GetCurrentProcess(), 4, ref s, (uint)Marshal.SizeOf(typeof(ThrottleState))); } // ProcessPowerThrottling
            catch (EntryPointNotFoundException) { return false; }
        }

        public static bool NoPowerThrottlingThisThread()
        {
            ThrottleState s = new ThrottleState(); s.Version = 1; s.ControlMask = 1; s.StateMask = 0;
            try { return SetThreadInformation(GetCurrentThread(), 3, ref s, (uint)Marshal.SizeOf(typeof(ThrottleState))); } // ThreadPowerThrottling
            catch (EntryPointNotFoundException) { return false; }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct PowerStatus { public byte AcLine, BatteryFlag, BatteryPct, SaverFlag; public int LifeTime, FullLifeTime; }
        [DllImport("kernel32.dll")]
        private static extern bool GetSystemPowerStatus(out PowerStatus s);

        // "AC" / "battery" / "", battery %, battery saver on.
        public static string PowerSource() { PowerStatus s; if (!GetSystemPowerStatus(out s)) return ""; return s.AcLine == 1 ? "AC" : s.AcLine == 0 ? "battery" : ""; }
        public static int BatteryPct() { PowerStatus s; if (!GetSystemPowerStatus(out s) || s.BatteryPct > 100) return -1; return s.BatteryPct; }
        public static bool BatterySaver() { PowerStatus s; return GetSystemPowerStatus(out s) && s.SaverFlag == 1; }

        [DllImport("powrprof.dll")]
        private static extern uint PowerGetEffectiveOverlayScheme(out Guid scheme);

        [DllImport("powrprof.dll")]
        private static extern uint CallNtPowerInformation(int level, IntPtr inBuf, uint inLen, out uint outBuf, uint outLen);

        // What programs ask of the power manager (SystemExecutionState): 1 system required, 2 display required
        // (a video or a presentation keeps the screen on), 0x40 away mode. -1 when Windows does not say.
        public static long ExecutionState()
        {
            uint s;
            try { if (CallNtPowerInformation(16, IntPtr.Zero, 0, out s, 4) != 0) return -1; }
            catch (EntryPointNotFoundException) { return -1; }
            catch (DllNotFoundException) { return -1; }
            return s;
        }

        // Windows 11 power mode from Settings > Power: efficiency / balanced / performance.
        public static string PowerMode()
        {
            Guid g;
            try { if (PowerGetEffectiveOverlayScheme(out g) != 0) return ""; }
            catch (EntryPointNotFoundException) { return ""; }
            catch (DllNotFoundException) { return ""; }
            string s = g.ToString().ToLowerInvariant();
            if (s == "961cc777-2547-4f9d-8174-7d86181b8a7a") return "efficiency";
            if (s == "3af9b8d9-7c97-431d-ad78-34a8bfea439f") return "better-battery";
            if (s == "00000000-0000-0000-0000-000000000000") return "balanced";
            if (s == "ded574b5-45a0-4f42-8737-46345c09c238") return "performance";
            return s;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);

        // Name of the process that owns the active window ("" if none).
        public static string ForegroundApp()
        {
            IntPtr h = GetForegroundWindow();
            if (h == IntPtr.Zero) return "";
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            try { using (System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById((int)pid)) return p.ProcessName; }
            catch { return ""; }
        }

        // Efficiency mode (EcoQoS) for the whole process: the background monitor runs on low clocks / E-cores.
        public static bool EcoMode()
        {
            ThrottleState s = new ThrottleState(); s.Version = 1; s.ControlMask = 1; s.StateMask = 1;
            try { return SetProcessInformation(GetCurrentProcess(), 4, ref s, (uint)Marshal.SizeOf(typeof(ThrottleState))); }
            catch (EntryPointNotFoundException) { return false; }
        }
    }

    // Freeze watch for the background monitor.
    // Stalls: a priority-15 thread wakes every 200 ms. If it wakes a second or more late, every ordinary
    //   thread was frozen as well: a driver DPC/interrupt storm, firmware (SMI), or sleep / Modern Standby.
    // Hangs: windows that stopped answering for 5+ s ("Not responding"), checked every 2 s.
    // Finished episodes are strings "yyyy-MM-dd HH:mm:ss|seconds|kind|process".
    public static class Watch
    {
        private delegate bool EnumProc(IntPtr hWnd, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc cb, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool IsHungAppWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern IntPtr HungWindowFromGhostWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassNameW(IntPtr hWnd, System.Text.StringBuilder name, int max);

        public static int StallMs = 1000;
        private static volatile bool running;
        private static Thread stallThread, hangThread;
        private static long maxLateMs;
        private static int hungNow;
        private static bool ghostApi = true;
        private static readonly object gate = new object();
        private static readonly List<string> done = new List<string>();
        private static readonly Dictionary<IntPtr, DateTime> hungSince = new Dictionary<IntPtr, DateTime>();
        private static readonly Dictionary<IntPtr, string> hungName = new Dictionary<IntPtr, string>();

        public static bool Running { get { return running; } }
        public static int HungNow { get { return hungNow; } }

        public static void Start()
        {
            if (running) return;
            running = true;
            stallThread = new Thread(StallLoop);
            stallThread.IsBackground = true;
            stallThread.Priority = ThreadPriority.Highest;
            stallThread.Start();
            hangThread = new Thread(HangLoop);
            hangThread.IsBackground = true;
            hangThread.Start();
        }

        public static void Stop()
        {
            running = false;
            if (stallThread != null) stallThread.Join(2000);
            if (hangThread != null) hangThread.Join(5000);
            lock (gate)
            {
                DateTime t = DateTime.Now;
                foreach (KeyValuePair<IntPtr, DateTime> kv in hungSince)
                    done.Add(Format(kv.Value, (t - kv.Value).TotalSeconds, "hang", hungName[kv.Key] + " (still hanging)"));
                hungSince.Clear(); hungName.Clear();
            }
        }

        // Largest wake-up delay since the last call, ms.
        public static long TakeMaxLateMs() { return Interlocked.Exchange(ref maxLateMs, 0); }

        public static string[] TakeEpisodes()
        {
            lock (gate) { string[] a = done.ToArray(); done.Clear(); return a; }
        }

        private static string Format(DateTime start, double sec, string kind, string what)
        {
            return start.ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture) + "|" +
                sec.ToString("0.0", System.Globalization.CultureInfo.InvariantCulture) + "|" + kind + "|" + what;
        }

        private static void StallLoop()
        {
            // Highest inside a below-normal process is still below ordinary apps; time-critical (15) is not.
            try { Thread.CurrentThread.Priority = ThreadPriority.Highest; } catch { }
            SetTimeCritical();
            Native.NoPowerThrottlingThisThread();
            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            long last = sw.ElapsedMilliseconds;
            while (running)
            {
                Thread.Sleep(200);
                long now = sw.ElapsedMilliseconds;
                long late = now - last - 200;
                last = now;
                if (late < 0) late = 0;
                long cur;
                do { cur = Interlocked.Read(ref maxLateMs); if (late <= cur) break; }
                while (Interlocked.CompareExchange(ref maxLateMs, late, cur) != cur);
                if (late >= StallMs)
                    lock (gate) { done.Add(Format(DateTime.Now.AddMilliseconds(-late), late / 1000.0, "stall", "")); }
            }
        }

        [DllImport("kernel32.dll")] private static extern IntPtr GetCurrentThread();
        [DllImport("kernel32.dll")] private static extern bool SetThreadPriority(IntPtr thread, int priority);
        private static void SetTimeCritical() { try { SetThreadPriority(GetCurrentThread(), 15); } catch { } } // THREAD_PRIORITY_TIME_CRITICAL

        private static string ProcName(IntPtr h)
        {
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            try { using (System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById((int)pid)) return p.ProcessName; }
            catch { return "pid " + pid; }
        }

        private static void HangLoop()
        {
            System.Text.StringBuilder cls = new System.Text.StringBuilder(64);
            while (running)
            {
                HashSet<IntPtr> now = new HashSet<IntPtr>();
                EnumProc cb = delegate (IntPtr h, IntPtr l)
                {
                    cls.Length = 0;
                    GetClassNameW(h, cls, 64);
                    if (cls.ToString() == "Ghost")
                    {
                        // Windows replaces a hung window with a "ghost" copy after 5 s; find the real one.
                        if (ghostApi)
                        {
                            try { IntPtr real = HungWindowFromGhostWindow(h); if (real != IntPtr.Zero) now.Add(real); }
                            catch (EntryPointNotFoundException) { ghostApi = false; }
                        }
                    }
                    else if (IsWindowVisible(h) && IsHungAppWindow(h)) now.Add(h);
                    return true;
                };
                try { EnumWindows(cb, IntPtr.Zero); } catch { }
                GC.KeepAlive(cb);
                DateTime t = DateTime.Now;
                lock (gate)
                {
                    foreach (IntPtr h in now)
                        if (!hungSince.ContainsKey(h)) { hungSince[h] = t.AddSeconds(-5); hungName[h] = ProcName(h); }
                    List<IntPtr> ended = new List<IntPtr>();
                    foreach (IntPtr h in hungSince.Keys) if (!now.Contains(h)) ended.Add(h);
                    foreach (IntPtr h in ended)
                    {
                        done.Add(Format(hungSince[h], (t - hungSince[h]).TotalSeconds, "hang", hungName[h]));
                        hungSince.Remove(h); hungName.Remove(h);
                    }
                    hungNow = hungSince.Count;
                }
                for (int i = 0; i < 20 && running; i++) Thread.Sleep(100);
            }
        }
    }

    // Full CPU load (one busy thread per logical CPU) plus a RAM check in a separate thread.
    // Threads are background threads at below-normal priority: the sampler keeps its timing,
    // and they die with the process if the window is closed.
    public static class Stress
    {
        private const int Stride = 16;                 // one counter per 128 bytes: no false sharing
        private const int BlockWords = 8 * 1024 * 1024; // 64 MB blocks
        private static volatile bool running;
        private static Thread[] threads = new Thread[0];
        private static long[] cpuUnits = new long[0];
        private static double sink;
        private static long memChecked, memErrors, memPasses, memAllocatedMB;
        private static string memFirstErrors = "", memNote = "";

        public static bool Running { get { return running; } }
        public static long MemCheckedMB { get { return Interlocked.Read(ref memChecked) / (1024 * 1024); } }
        public static long MemErrors { get { return Interlocked.Read(ref memErrors); } }
        public static long MemPasses { get { return Interlocked.Read(ref memPasses); } }
        public static long MemAllocatedMB { get { return Interlocked.Read(ref memAllocatedMB); } }
        public static string MemFirstErrors { get { return memFirstErrors; } }
        public static string MemNote { get { return memNote; } }

        public static void Start(int cpuThreads, int memMB)
        {
            if (running) return;
            running = true;
            cpuUnits = new long[Math.Max(1, cpuThreads) * Stride];
            memChecked = 0; memErrors = 0; memPasses = 0; memAllocatedMB = 0; memFirstErrors = ""; memNote = "";
            List<Thread> list = new List<Thread>();
            for (int i = 0; i < cpuThreads; i++)
            {
                int slot = i * Stride;
                Thread t = new Thread(() => CpuLoop(slot));
                t.IsBackground = true;
                t.Priority = ThreadPriority.BelowNormal;
                t.Start();
                list.Add(t);
            }
            if (memMB >= 64)
            {
                Thread t = new Thread(() => MemLoop(memMB));
                t.IsBackground = true;
                t.Priority = ThreadPriority.BelowNormal;
                t.Start();
                list.Add(t);
            }
            threads = list.ToArray();
        }

        public static void Stop()
        {
            running = false;
            foreach (Thread t in threads) t.Join(5000);
            threads = new Thread[0];
        }

        // Work done so far by all CPU threads; one unit = 8 million multiply-adds.
        public static double CpuUnits()
        {
            long[] u = cpuUnits;
            double sum = 0;
            for (int i = 0; i < u.Length; i += Stride) sum += Interlocked.Read(ref u[i]);
            return sum;
        }

        private static void CpuLoop(int slot)
        {
            Native.NoPowerThrottlingThisThread();
            double a = 1.0 + slot * 1e-9, b = 1.1, c = 1.2, d = 1.3, e = 1.4, f = 1.5, g = 1.6, h = 1.7;
            const double m = 0.9999999, k = 1e-7;
            while (running)
            {
                for (int i = 0; i < 1000000; i++)
                {
                    a = a * m + k; b = b * m + k; c = c * m + k; d = d * m + k;
                    e = e * m + k; f = f * m + k; g = g * m + k; h = h * m + k;
                }
                Interlocked.Increment(ref cpuUnits[slot]);
            }
            sink = a + b + c + d + e + f + g + h; // keeps the JIT from dropping the loop
        }

        // Writes a pseudo-random pattern (inverted on even passes) and reads it back.
        private static void MemLoop(int mb)
        {
            Native.NoPowerThrottlingThisThread();
            List<ulong[]> blocks = new List<ulong[]>();
            try
            {
                for (int i = 0; i < mb / 64 && running; i++) blocks.Add(new ulong[BlockWords]);
            }
            catch (OutOfMemoryException) { memNote = "could allocate only " + (blocks.Count * 64) + " MB"; }
            Interlocked.Exchange(ref memAllocatedMB, blocks.Count * 64L);
            ulong pass = 0;
            while (running && blocks.Count > 0)
            {
                pass++;
                bool invert = (pass & 1) == 0;
                for (int b = 0; b < blocks.Count && running; b++) Fill(blocks[b], Seed(pass, b), invert);
                for (int b = 0; b < blocks.Count && running; b++)
                {
                    Verify(blocks[b], Seed(pass, b), invert, b);
                    Interlocked.Add(ref memChecked, (long)BlockWords * 8);
                }
                if (running) Interlocked.Increment(ref memPasses);
            }
            blocks.Clear();
        }

        private static ulong Seed(ulong pass, int block)
        {
            ulong x = (pass * 0x9E3779B97F4A7C15UL) ^ ((ulong)(block + 1) * 0xD1B54A32D192ED03UL);
            return x == 0 ? 1UL : x;
        }

        private static void Fill(ulong[] a, ulong x, bool invert)
        {
            for (int i = 0; i < a.Length; i++)
            {
                x ^= x << 13; x ^= x >> 7; x ^= x << 17;
                a[i] = invert ? ~x : x;
            }
        }

        private static void Verify(ulong[] a, ulong x, bool invert, int block)
        {
            for (int i = 0; i < a.Length; i++)
            {
                x ^= x << 13; x ^= x >> 7; x ^= x << 17;
                ulong want = invert ? ~x : x;
                if (a[i] != want)
                {
                    long n = Interlocked.Increment(ref memErrors);
                    if (n <= 5)
                        memFirstErrors += string.Format("block {0} word {1}: expected {2:X16}, read {3:X16}, bad bits {4:X16}; ",
                            block, i, want, a[i], want ^ a[i]);
                }
            }
        }
    }

    // Video adapters through the same kernel interface Task Manager uses (no admin rights needed).
    // Integrated vs discrete: Windows marks the two halves of a hybrid laptop itself; a lone adapter is judged by name.
    public sealed class GpuLoad
    {
        public string Luid; public string Name; public string Kind;
        public double Pct; public int TopPid; public double TopPidPct; public double TempC = double.NaN;
    }

    public static class Gpus
    {
        [StructLayout(LayoutKind.Sequential)] struct LUID { public uint Low; public int High; }
        [StructLayout(LayoutKind.Sequential)] struct ADAPTERINFO { public uint hAdapter; public LUID Luid; public uint NumOfSources; public int Precise; }
        [StructLayout(LayoutKind.Sequential)] struct ENUM2 { public uint NumAdapters; public IntPtr pAdapters; }
        [StructLayout(LayoutKind.Sequential)] struct QAI { public uint hAdapter; public int Type; public IntPtr pData; public uint Size; }
        [StructLayout(LayoutKind.Sequential)] struct OPENLUID { public LUID Luid; public uint hAdapter; }
        [StructLayout(LayoutKind.Sequential)] struct CLOSE { public uint hAdapter; }
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)] struct REGINFO
        {
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string AdapterString;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string BiosString;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string DacType;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)] public string ChipType;
        }
        [StructLayout(LayoutKind.Sequential)] struct PERF
        {
            public uint PhysicalAdapterIndex; public ulong MemFreq, MaxMemFreq, MaxMemFreqOC, MemBw, PcieBw;
            public uint FanRPM, Power, Temperature; public byte PowerStateOverride;
        }
        [DllImport("gdi32.dll")] static extern int D3DKMTEnumAdapters2(ref ENUM2 p);
        [DllImport("gdi32.dll")] static extern int D3DKMTQueryAdapterInfo(ref QAI p);
        [DllImport("gdi32.dll")] static extern int D3DKMTOpenAdapterFromLuid(ref OPENLUID p);
        [DllImport("gdi32.dll")] static extern int D3DKMTCloseAdapter(ref CLOSE p);
        const int QAI_REGISTRYINFO = 8, QAI_ADAPTERTYPE = 15, QAI_PERFDATA = 62;
        const uint T_RENDER = 0x1, T_SOFTWARE = 0x4, T_HYBRID_DISCRETE = 0x10, T_HYBRID_INTEGRATED = 0x20, T_INDIRECT = 0x40, T_COMPUTE_ONLY = 0x800;

        sealed class Adapter { public string Key; public LUID Luid; public string Name; public string Kind; }
        static List<Adapter> list;

        static int Query(uint h, int type, IntPtr buf, int size)
        {
            var q = new QAI { hAdapter = h, Type = type, pData = buf, Size = (uint)size };
            return D3DKMTQueryAdapterInfo(ref q);
        }
        static string KeyOf(LUID l) { return string.Format("0x{0:x8}_0x{1:x8}", l.High, l.Low); }

        // Rendering adapters, without the software renderer, compute-only NPUs and virtual displays. Cached.
        public static int Refresh()
        {
            var r = new List<Adapter>();
            try
            {
                var e = new ENUM2();
                if (D3DKMTEnumAdapters2(ref e) != 0 || e.NumAdapters == 0) { list = r; return 0; }
                int sz = Marshal.SizeOf(typeof(ADAPTERINFO));
                IntPtr arr = Marshal.AllocHGlobal(sz * (int)e.NumAdapters);
                IntPtr buf = Marshal.AllocHGlobal(4096);
                try
                {
                    e.pAdapters = arr;
                    if (D3DKMTEnumAdapters2(ref e) == 0)
                    {
                        for (int i = 0; i < e.NumAdapters; i++)
                        {
                            var a = (ADAPTERINFO)Marshal.PtrToStructure(new IntPtr(arr.ToInt64() + i * sz), typeof(ADAPTERINFO));
                            uint type = 0;
                            Marshal.WriteInt32(buf, 0);
                            if (Query(a.hAdapter, QAI_ADAPTERTYPE, buf, 4) == 0) type = (uint)Marshal.ReadInt32(buf);
                            string name = "";
                            if (Query(a.hAdapter, QAI_REGISTRYINFO, buf, Marshal.SizeOf(typeof(REGINFO))) == 0)
                                name = (((REGINFO)Marshal.PtrToStructure(buf, typeof(REGINFO))).AdapterString ?? "").Trim();
                            var c = new CLOSE { hAdapter = a.hAdapter }; D3DKMTCloseAdapter(ref c);
                            if ((type & T_RENDER) == 0 || (type & (T_SOFTWARE | T_INDIRECT | T_COMPUTE_ONLY)) != 0) continue;
                            string kind;
                            if ((type & T_HYBRID_INTEGRATED) != 0) kind = "integrated";
                            else if ((type & T_HYBRID_DISCRETE) != 0) kind = "discrete";
                            else kind = GuessKind(name);
                            r.Add(new Adapter { Key = KeyOf(a.Luid), Luid = a.Luid, Name = name, Kind = kind });
                        }
                    }
                }
                finally { Marshal.FreeHGlobal(buf); Marshal.FreeHGlobal(arr); }
            }
            catch { }
            list = r;
            return r.Count;
        }

        static string GuessKind(string n)
        {
            string s = (n ?? "").ToLowerInvariant();
            if (s.Contains("nvidia") || s.Contains("radeon rx") || s.Contains(" rx ") || s.Contains("radeon pro") || s.Contains("arc(tm) a") || s.Contains("arc a")) return "discrete";
            if (s.Contains("intel") || s.Contains("radeon(tm) graphics") || s.Contains("radeon graphics") || s.Contains("vega") || s.Contains("radeon(tm) 7") || s.Contains("radeon 7") || s.Contains("adreno")) return "integrated";
            return "integrated";
        }

        public static string[] Describe()
        {
            if (list == null) Refresh();
            var r = new List<string>();
            foreach (var a in list) r.Add(a.Kind + ": " + a.Name);
            return r.ToArray();
        }

        // Temperature the driver reports (Task Manager shows the same); integrated GPUs usually report none.
        // Called only for an adapter that is busy anyway, so a sleeping discrete GPU is never woken.
        static double Temp(LUID l)
        {
            var o = new OPENLUID { Luid = l };
            if (D3DKMTOpenAdapterFromLuid(ref o) != 0) return double.NaN;
            IntPtr buf = Marshal.AllocHGlobal(128);
            try
            {
                for (int i = 0; i < 128; i++) Marshal.WriteByte(buf, i, 0);
                if (Query(o.hAdapter, QAI_PERFDATA, buf, Marshal.SizeOf(typeof(PERF))) != 0) return double.NaN;
                var p = (PERF)Marshal.PtrToStructure(buf, typeof(PERF));
                return p.Temperature > 0 && p.Temperature < 1500 ? p.Temperature / 10.0 : double.NaN;
            }
            finally { Marshal.FreeHGlobal(buf); var c = new CLOSE { hAdapter = o.hAdapter }; D3DKMTCloseAdapter(ref c); }
        }

        // names/values: the "\GPU Engine(*)\Utilization Percentage" series, instances like
        // pid_1234_luid_0x00000000_0x000114F8_phys_0_eng_0_engtype_3D. Adapter load = its busiest engine
        // (the number Task Manager shows); the top process = the one with the busiest single engine.
        public static GpuLoad[] Measure(string[] names, double[] values, bool withTemp)
        {
            if (list == null) Refresh();
            var eng = new Dictionary<string, double>();
            var pidEng = new Dictionary<string, double>();
            for (int i = 0; names != null && i < names.Length && i < values.Length; i++)
            {
                double v = values[i];
                if (double.IsNaN(v) || v <= 0 || v > 1000) continue;   // > 1000 %: a counter glitch, not real load
                string n = names[i];
                int a = n.IndexOf("_luid_", StringComparison.Ordinal), b = n.IndexOf("_phys_", StringComparison.Ordinal), c = n.IndexOf("_eng_", StringComparison.Ordinal);
                if (!n.StartsWith("pid_", StringComparison.Ordinal) || a < 0 || b < a || c < b) continue;
                string pid = n.Substring(4, a - 4);
                string luid = n.Substring(a + 6, b - a - 6).ToLowerInvariant();
                int d = n.IndexOf('_', c + 5);
                string engine = luid + "|" + n.Substring(b + 6, (d < 0 ? n.Length : d) - b - 6);
                double x; eng.TryGetValue(engine, out x); eng[engine] = x + v;
                string pk = luid + "|" + pid + "|" + engine;
                pidEng.TryGetValue(pk, out x); pidEng[pk] = x + v;
            }
            var res = new List<GpuLoad>();
            foreach (var ad in list)
            {
                var g = new GpuLoad { Luid = ad.Key, Name = ad.Name, Kind = ad.Kind };
                foreach (var kv in eng) if (kv.Key.StartsWith(ad.Key + "|", StringComparison.Ordinal) && kv.Value > g.Pct) g.Pct = kv.Value;
                foreach (var kv in pidEng)
                {
                    if (!kv.Key.StartsWith(ad.Key + "|", StringComparison.Ordinal) || kv.Value <= g.TopPidPct) continue;
                    int pid; string[] parts = kv.Key.Split('|');
                    if (int.TryParse(parts[1], out pid)) { g.TopPid = pid; g.TopPidPct = kv.Value; }
                }
                if (g.Pct > 100) g.Pct = 100;
                if (g.TopPidPct > 100) g.TopPidPct = 100;
                if (withTemp && g.Pct >= 1) g.TempC = Temp(ad.Luid);
                res.Add(g);
            }
            return res.ToArray();
        }
    }
}

namespace HeatDiag
{
    // Appends to a file in a folder the user owns, from an elevated process: refuses when the opened file has a second
    // hard link or its final path differs from the one asked for (junction/symlink), so a planted link cannot
    // redirect the write to a system file.
    public static class SafeFile
    {
        [StructLayout(LayoutKind.Sequential)]
        struct Info { public uint Attr, C1, C2, A1, A2, W1, W2, Vol, SizeHigh, SizeLow, Links, IdxHigh, IdxLow; }
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern bool GetFileInformationByHandle(Microsoft.Win32.SafeHandles.SafeFileHandle h, out Info i);
        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern uint GetFinalPathNameByHandleW(Microsoft.Win32.SafeHandles.SafeFileHandle h, System.Text.StringBuilder buf, uint len, uint flags);

        public static void Append(string path, string header, string text)
        {
            using (var fs = new System.IO.FileStream(path, System.IO.FileMode.OpenOrCreate, System.IO.FileAccess.Write, System.IO.FileShare.Read))
            {
                Info i;
                if (!GetFileInformationByHandle(fs.SafeFileHandle, out i)) throw new System.IO.IOException("no file information: " + path);
                if (i.Links > 1) throw new System.IO.IOException("refused, the file has another hard link: " + path);
                var sb = new System.Text.StringBuilder(1024);
                uint n = GetFinalPathNameByHandleW(fs.SafeFileHandle, sb, 1024, 0);
                string fin = sb.ToString();
                if (fin.StartsWith(@"\\?\")) fin = fin.Substring(4);
                if (n == 0 || n >= 1024 || !string.Equals(System.IO.Path.GetFullPath(fin), System.IO.Path.GetFullPath(path), StringComparison.OrdinalIgnoreCase))
                    throw new System.IO.IOException("refused, " + path + " leads to " + fin);
                bool fresh = fs.Length == 0;
                fs.Seek(0, System.IO.SeekOrigin.End);
                var enc = new System.Text.UTF8Encoding(false);
                if (fresh) { var pre = new System.Text.UTF8Encoding(true).GetPreamble(); fs.Write(pre, 0, pre.Length); if (!string.IsNullOrEmpty(header)) { var hb = enc.GetBytes(header); fs.Write(hb, 0, hb.Length); } }
                var b = enc.GetBytes(text); fs.Write(b, 0, b.Length);
            }
        }
    }
}

namespace HeatDiag
{
    public sealed class DeviceProblem { public int Code; public string Class = "", Name = "", Id = ""; }

    // Present devices with a problem code (the yellow mark in Device Manager), asked from the Configuration Manager:
    // no admin rights, no localized text to parse, well under a second (WMI's Win32_PnPEntity can take half a minute).
    public static class Devices
    {
        [DllImport("cfgmgr32.dll", CharSet = CharSet.Unicode)] private static extern int CM_Get_Device_ID_List_SizeW(out int len, string filter, int flags);
        [DllImport("cfgmgr32.dll", CharSet = CharSet.Unicode)] private static extern int CM_Get_Device_ID_ListW(string filter, [Out] char[] buffer, int len, int flags);
        [DllImport("cfgmgr32.dll", CharSet = CharSet.Unicode)] private static extern int CM_Locate_DevNodeW(out int node, string id, int flags);
        [DllImport("cfgmgr32.dll")] private static extern int CM_Get_DevNode_Status(out int status, out int problem, int node, int flags);
        [DllImport("cfgmgr32.dll", CharSet = CharSet.Unicode)] private static extern int CM_Get_DevNode_Registry_PropertyW(int node, int prop, out int type, [Out] char[] buffer, ref int bytes, int flags);
        private const int Present = 0x100, HasProblem = 0x400, DeviceDesc = 1, ClassName = 8, FriendlyName = 13;

        // How many present devices the last call looked at: 0 means the list itself could not be read.
        public static int Scanned;

        private static string Prop(int node, int prop)
        {
            char[] b = new char[512];
            int bytes = b.Length * 2, type;
            if (CM_Get_DevNode_Registry_PropertyW(node, prop, out type, b, ref bytes, 0) != 0) return "";
            string s = new string(b, 0, Math.Min(b.Length, bytes / 2));
            int z = s.IndexOf('\0');
            if (z >= 0) s = s.Substring(0, z);
            if (s.StartsWith("@") && s.LastIndexOf(';') > 0) s = s.Substring(s.LastIndexOf(';') + 1);
            return s.Trim();
        }

        public static DeviceProblem[] Problems()
        {
            List<DeviceProblem> r = new List<DeviceProblem>();
            Scanned = 0;
            int len;
            if (CM_Get_Device_ID_List_SizeW(out len, null, Present) != 0 || len < 2) return r.ToArray();
            char[] buf = new char[len + 4096];   // a device may arrive between the two calls
            if (CM_Get_Device_ID_ListW(null, buf, buf.Length, Present) != 0) return r.ToArray();
            foreach (string id in new string(buf).Split(new char[] { '\0' }, StringSplitOptions.RemoveEmptyEntries))
            {
                int node, status, problem;
                if (CM_Locate_DevNodeW(out node, id, 0) != 0 || CM_Get_DevNode_Status(out status, out problem, node, 0) != 0) continue;
                Scanned++;
                if ((status & HasProblem) == 0 || problem == 0) continue;
                DeviceProblem p = new DeviceProblem();
                p.Code = problem;
                p.Id = id;
                p.Class = Prop(node, ClassName);
                p.Name = Prop(node, FriendlyName);
                if (p.Name.Length == 0) p.Name = Prop(node, DeviceDesc);
                r.Add(p);
            }
            return r.ToArray();
        }
    }
}
