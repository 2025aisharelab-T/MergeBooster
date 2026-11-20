using System;
using System.Runtime.InteropServices;

namespace ExcelDiffAggregator
{
    // COM retry filter: when Excel answers "busy, try later" (RPC_E_CALL_REJECTED) the call is repeated
    // for a while instead of failing at once. Must be registered on the STA thread that talks to Excel.
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleMessageFilter
    {
        [PreserveSig] int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo);
        [PreserveSig] int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType);
        [PreserveSig] int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType);
    }

    internal class ComMessageFilter : IOleMessageFilter
    {
        private const int RetryForMs = 30000;   // Excel이 바쁘면 최대 30초까지 다시 시도
        private const int RetryAfterMs = 150;

        [DllImport("ole32.dll")]
        private static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);

        public static bool Register()
        {
            try
            {
                IOleMessageFilter old;
                return CoRegisterMessageFilter(new ComMessageFilter(), out old) == 0;
            }
            catch (Exception ex)
            {
                DebugLog.Error("COM 재시도 필터 등록 실패 (재시도 없이 진행)", ex);
                return false;
            }
        }

        public static void Revoke()
        {
            try
            {
                IOleMessageFilter old;
                CoRegisterMessageFilter(null, out old);
            }
            catch { }
        }

        public int HandleInComingCall(int dwCallType, IntPtr hTaskCaller, int dwTickCount, IntPtr lpInterfaceInfo)
        {
            return 0; // SERVERCALL_ISHANDLED
        }

        public int RetryRejectedCall(IntPtr hTaskCallee, int dwTickCount, int dwRejectType)
        {
            // 2 = SERVERCALL_RETRYLATER: Excel is busy (dialog, edit mode, recalculation)
            if (dwRejectType == 2 && dwTickCount < RetryForMs) return RetryAfterMs;
            return -1; // give up → the caller sees RPC_E_CALL_REJECTED
        }

        public int MessagePending(IntPtr hTaskCallee, int dwTickCount, int dwPendingType)
        {
            return 2; // PENDINGMSG_WAITDEFPROCESS
        }
    }

    // Thrown when Excel itself is gone or keeps refusing calls: continuing would only fail every remaining cell
    internal class ExcelLostException : Exception
    {
        public ExcelLostException(string message, Exception inner) : base(message, inner) { }
    }

    // One hidden Excel instance owned by this program: isolated from the user's own Excel work while it runs,
    // and always gone afterwards (killed if Quit does not end it, so it never keeps the base file locked).
    internal class ExcelSession
    {
        private const int QuitWaitMs = 5000;

        [DllImport("user32.dll")]
        private static extern int GetWindowThreadProcessId(IntPtr hWnd, out int processId);

        public dynamic App;
        private int pid;
        private bool restoreRemote;
        private bool remoteOriginal;

        // Marker so a crash that left IgnoreRemoteRequests on can be undone on the next run
        private static string MarkerPath
        {
            get
            {
                string dir = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MergeBooster");
                return System.IO.Path.Combine(dir, "ignore_remote.flag");
            }
        }

        public static ExcelSession Start()
        {
            Type excelType = Type.GetTypeFromProgID("Excel.Application");
            if (excelType == null) throw new Exception("Microsoft Excel이 이 컴퓨터에 설치되어 있지 않습니다.");

            ExcelSession s = new ExcelSession();
            s.App = Activator.CreateInstance(excelType);
            dynamic excel = s.App;

            try
            {
                int hwnd = Convert.ToInt32(excel.Hwnd);
                int id;
                GetWindowThreadProcessId(new IntPtr(hwnd), out id);
                s.pid = id;
            }
            catch (Exception ex) { DebugLog.Error("Excel 프로세스 번호 확인 실패", ex); }

            // Files the user double-clicks while we run must open in their own Excel, not in this hidden one
            try
            {
                bool current = Convert.ToBoolean(excel.IgnoreRemoteRequests);
                bool leftOver = System.IO.File.Exists(MarkerPath);
                s.remoteOriginal = leftOver ? false : current;
                excel.IgnoreRemoteRequests = true;
                s.restoreRemote = true;
                try
                {
                    System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(MarkerPath));
                    System.IO.File.WriteAllText(MarkerPath, DateTime.Now.ToString("s"));
                }
                catch { }
            }
            catch (Exception ex) { DebugLog.Error("IgnoreRemoteRequests 설정 실패", ex); }

            try { excel.Visible = false; } catch { }
            try { excel.Interactive = false; } catch { }
            try { excel.DisplayAlerts = false; } catch { }
            try { excel.ScreenUpdating = false; } catch { }
            try { excel.EnableEvents = false; } catch { }
            try { excel.AskToUpdateLinks = false; } catch { }
            try { excel.AutomationSecurity = 3; } catch { }
            try { excel.FeatureInstall = 0; } catch { }
            try { excel.Calculation = -4135; } catch { }
            DebugLog.Write("DEBUG", "Excel 시작 (프로세스 " + s.pid + ")");
            return s;
        }

        // Quit, restore the user's settings, and make sure the process is really gone
        public void Shutdown()
        {
            dynamic excel = App;
            App = null;
            bool quitOk = false;
            if ((object)excel != null)
            {
                if (restoreRemote)
                {
                    try
                    {
                        excel.IgnoreRemoteRequests = remoteOriginal;
                        try { System.IO.File.Delete(MarkerPath); } catch { }
                    }
                    catch { }
                }
                try { excel.Interactive = true; } catch { }
                try { excel.Quit(); quitOk = true; } catch (Exception ex) { DebugLog.Error("Excel Quit 실패", ex); }
                try { Marshal.FinalReleaseComObject((object)excel); } catch { }
            }
            excel = null;
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            if (pid <= 0) return;
            try
            {
                System.Diagnostics.Process p = System.Diagnostics.Process.GetProcessById(pid);
                if (!p.WaitForExit(quitOk ? QuitWaitMs : 500))
                {
                    p.Kill();
                    p.WaitForExit(3000);
                    DebugLog.Write("DEBUG", "종료되지 않은 Excel 프로세스 " + pid + " 강제 종료");
                }
            }
            catch (ArgumentException) { }   // already exited
            catch (Exception ex) { DebugLog.Error("Excel 프로세스 정리 실패", ex); }
            pid = 0;
        }

        // Excel is gone, or answered "busy" past the retry window: further calls cannot succeed
        public static bool IsFatal(Exception ex)
        {
            for (Exception e = ex; e != null; e = e.InnerException)
            {
                COMException ce = e as COMException;
                if (ce != null)
                {
                    uint hr = (uint)ce.ErrorCode;
                    if (hr == 0x80010108 || hr == 0x80010114 || hr == 0x800706BA || hr == 0x800706BE || hr == 0x80010001 || hr == 0x8001010A)
                        return true;
                }
                if (e is InvalidComObjectException) return true;
            }
            return false;
        }
    }
}
