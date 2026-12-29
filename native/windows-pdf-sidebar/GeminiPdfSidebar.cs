using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Threading;

namespace GeminiPdfSidebar
{
    internal static class Logger
    {
        private static readonly object SyncLock = new object();
        private static readonly string LogDir = System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".gemini-office",
            "logs"
        );
        private static readonly string LogFile = System.IO.Path.Combine(LogDir, "pdf-sidebar.log");

        public static void Info(string message) { Write("INFO", message); }
        public static void Error(string message) { Write("ERROR", message); }

        private static void Write(string level, string message)
        {
            lock (SyncLock)
            {
                try
                {
                    if (!Directory.Exists(LogDir)) Directory.CreateDirectory(LogDir);
                    FileInfo fi = new FileInfo(LogFile);
                    if (fi.Exists && fi.Length > 2 * 1024 * 1024)
                    {
                        string prev = System.IO.Path.Combine(LogDir, "pdf-sidebar.prev.log");
                        if (File.Exists(prev)) File.Delete(prev);
                        File.Move(LogFile, prev);
                    }
                    File.AppendAllText(LogFile, string.Format("[{0:O}] [{1}] {2}{3}", DateTime.UtcNow, level, message, Environment.NewLine), Encoding.UTF8);
                }
                catch { }
            }
        }
    }

    internal static class Native
    {
        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_NOACTIVATE = 0x08000000;
        public const int DWMWA_TRANSITIONS_FORCEDISABLED = 3;
        public const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;
        public const int DWMWA_CLOAKED = 14;
        public const uint MONITOR_DEFAULTTONEAREST = 0x00000002;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOZORDER = 0x0004;
        public const uint SWP_SHOWWINDOW = 0x0040;
        public const uint SWP_HIDEWINDOW = 0x0080;
        public const uint SWP_ASYNCWINDOWPOS = 0x4000;
        public const int SW_HIDE = 0;
        public const int SW_SHOWNORMAL = 1;
        public const int SW_SHOWMAXIMIZED = 3;
        public const int SW_MAXIMIZE = 3;
        public const int SW_SHOWNOACTIVATE = 4;
        public const int SW_MINIMIZE = 6;
        public const int SW_RESTORE = 9;
        public const uint GW_HWNDPREV = 3;
        public const uint MONITOR_DEFAULTTOPRIMARY = 0x00000001;
        public const uint WINEVENT_OUTOFCONTEXT = 0x0000;
        public const uint WINEVENT_SKIPOWNPROCESS = 0x0002;
        public const uint EVENT_SYSTEM_FOREGROUND = 0x0003;
        public const uint EVENT_SYSTEM_MOVESIZESTART = 0x000A;
        public const uint EVENT_SYSTEM_MOVESIZEEND = 0x000B;
        public const uint EVENT_SYSTEM_MINIMIZESTART = 0x0016;
        public const uint EVENT_SYSTEM_MINIMIZEEND = 0x0017;
        public const int VK_LBUTTON = 0x01;
        public const int WM_HOTKEY = 0x0312;
        public const int HOTKEY_ID = 0x4750;
        public const uint MOD_CONTROL = 0x0002;
        public const uint MOD_ALT = 0x0001;
        public const uint VK_G = 0x47;
        public const uint VK_F5 = 0x74;
        public const ushort VK_CONTROL = 0x11;
        public const ushort VK_SHIFT = 0x10;
        public const ushort VK_R = 0x52;
        public const uint INPUT_KEYBOARD = 1;
        public const uint KEYEVENTF_KEYUP = 0x0002;
        public const uint WM_KEYDOWN = 0x0100;
        public const uint WM_KEYUP = 0x0101;
        public const uint WM_SETICON = 0x0080;
        public const int ICON_SMALL = 0;
        public const int ICON_BIG = 1;
        public const uint IMAGE_ICON = 1;
        public const uint LR_LOADFROMFILE = 0x0010;
        public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        public static readonly IntPtr HWND_NOTOPMOST = new IntPtr(-2);
        public static readonly IntPtr HWND_TOP = IntPtr.Zero;

        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);
        public delegate void WinEventDelegate(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime);

        [StructLayout(LayoutKind.Sequential)]
        public struct MOUSEINPUT
        {
            public int dx;
            public int dy;
            public uint mouseData;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct KEYBDINPUT
        {
            public ushort wVk;
            public ushort wScan;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Explicit)]
        public struct INPUTUNION
        {
            [FieldOffset(0)]
            public MOUSEINPUT mi;
            [FieldOffset(0)]
            public KEYBDINPUT ki;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct INPUT
        {
            public uint type;
            public INPUTUNION U;
        }

        [DllImport("user32.dll", SetLastError = true)] public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        public static void SendCtrlShiftR()
        {
            INPUT[] inputs = new INPUT[6];
            ushort[] downKeys = new ushort[] { VK_CONTROL, VK_SHIFT, VK_R };
            for (int i = 0; i < 3; i++)
            {
                inputs[i].type = INPUT_KEYBOARD;
                inputs[i].U.ki.wVk = downKeys[i];
                inputs[i].U.ki.dwFlags = 0;
            }
            ushort[] upKeys = new ushort[] { VK_R, VK_SHIFT, VK_CONTROL };
            for (int i = 0; i < 3; i++)
            {
                inputs[3 + i].type = INPUT_KEYBOARD;
                inputs[3 + i].U.ki.wVk = upKeys[i];
                inputs[3 + i].U.ki.dwFlags = KEYEVENTF_KEYUP;
            }
            SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(INPUT)));
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
            public int Width { get { return Right - Left; } }
            public int Height { get { return Bottom - Top; } }
        }

        public struct MARGIN
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct WINDOWPLACEMENT
        {
            public int length;
            public int flags;
            public int showCmd;
            public POINT ptMinPosition;
            public POINT ptMaxPosition;
            public RECT rcNormalPosition;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct GUITHREADINFO
        {
            public int cbSize;
            public int flags;
            public IntPtr hwndActive;
            public IntPtr hwndFocus;
            public IntPtr hwndCapture;
            public IntPtr hwndMenuOwner;
            public IntPtr hwndMoveSize;
            public IntPtr hwndCaret;
            public RECT rcCaret;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
        public struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public uint dwFlags;
        }

        [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern bool IsZoomed(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);
        [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);
        [DllImport("user32.dll")] public static extern bool GetWindowPlacement(IntPtr hWnd, ref WINDOWPLACEMENT lpwndpl);
        [DllImport("user32.dll")] public static extern bool SetWindowPlacement(IntPtr hWnd, [In] ref WINDOWPLACEMENT lpwndpl);
        [DllImport("user32.dll")] public static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO lpgui);
        [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);
        [DllImport("user32.dll")] public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);
        [DllImport("user32.dll")] public static extern IntPtr SetWinEventHook(uint eventMin, uint eventMax, IntPtr hmodWinEventProc, WinEventDelegate lpfnWinEventProc, uint idProcess, uint idThread, uint dwFlags);
        [DllImport("user32.dll")] public static extern bool UnhookWinEvent(IntPtr hWinEventHook);
        [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr hWnd, int nIndex);
        [DllImport("user32.dll")] public static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);
        [DllImport("user32.dll")] public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);
        [DllImport("user32.dll")] public static extern bool UnregisterHotKey(IntPtr hWnd, int id);
        [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)] public static extern IntPtr LoadImage(IntPtr hinst, string lpszName, uint uType, int cxDesired, int cyDesired, uint fuLoad);
        [DllImport("user32.dll", SetLastError = true)] public static extern bool DestroyIcon(IntPtr hIcon);
        [DllImport("user32.dll")] public static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);
        [DllImport("user32.dll")] public static extern IntPtr MonitorFromPoint(POINT pt, uint dwFlags);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);
        [DllImport("shcore.dll")] public static extern int GetDpiForMonitor(IntPtr hmonitor, int dpiType, out uint dpiX, out uint dpiY);
        [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out RECT pvAttribute, int cbAttribute);
        [DllImport("dwmapi.dll")] public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out int pvAttribute, int cbAttribute);
        [DllImport("dwmapi.dll")] public static extern int DwmSetWindowAttribute(IntPtr hwnd, int dwAttribute, ref int pvAttribute, int cbAttribute);

        public static void SetDwmTransitionsDisabled(IntPtr hWnd, bool disabled)
        {
            if (hWnd == IntPtr.Zero || !IsWindow(hWnd)) return;
            try
            {
                int val = disabled ? 1 : 0;
                DwmSetWindowAttribute(hWnd, DWMWA_TRANSITIONS_FORCEDISABLED, ref val, Marshal.SizeOf(typeof(int)));
            }
            catch { }
        }

        public static string GetClassNameStr(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero) return "";
            StringBuilder sb = new StringBuilder(256);
            GetClassName(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        public static string GetWindowTextStr(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero) return "";
            StringBuilder sb = new StringBuilder(512);
            GetWindowText(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        public static bool IsCloaked(IntPtr hWnd)
        {
            try
            {
                int cloaked = 0;
                int hr = DwmGetWindowAttribute(hWnd, DWMWA_CLOAKED, out cloaked, Marshal.SizeOf(typeof(int)));
                return hr == 0 && cloaked != 0;
            }
            catch { return false; }
        }

        public static RECT GetVisualRect(IntPtr hWnd)
        {
            RECT r;
            try
            {
                if (DwmGetWindowAttribute(hWnd, DWMWA_EXTENDED_FRAME_BOUNDS, out r, Marshal.SizeOf(typeof(RECT))) == 0)
                {
                    if (r.Width > 0 && r.Height > 0) return r;
                }
            }
            catch { }
            GetWindowRect(hWnd, out r);
            return r;
        }

        public static MARGIN GetFramePadding(IntPtr hWnd)
        {
            MARGIN m = new MARGIN();
            if (hWnd == IntPtr.Zero || !IsWindow(hWnd) || IsIconic(hWnd)) return m;
            RECT wr;
            RECT dr;
            if (!GetWindowRect(hWnd, out wr)) return m;
            try
            {
                if (DwmGetWindowAttribute(hWnd, DWMWA_EXTENDED_FRAME_BOUNDS, out dr, Marshal.SizeOf(typeof(RECT))) == 0 &&
                    dr.Width > 0 && dr.Height > 0)
                {
                    int padL = Math.Max(0, dr.Left - wr.Left);
                    int padT = Math.Max(0, dr.Top - wr.Top);
                    int padR = Math.Max(0, wr.Right - dr.Right);
                    int padB = Math.Max(0, wr.Bottom - dr.Bottom);
                    if (padL <= 40 && padT <= 40 && padR <= 40 && padB <= 40)
                    {
                        m.Left = padL;
                        m.Top = padT;
                        m.Right = padR;
                        m.Bottom = padB;
                    }
                }
            }
            catch { }
            return m;
        }

        public static bool SetVisualRect(IntPtr hWnd, int vLeft, int vTop, int vWidth, int vHeight, IntPtr zOrder, uint flags)
        {
            MARGIN pad = GetFramePadding(hWnd);
            int x = vLeft - pad.Left;
            int y = vTop - pad.Top;
            int w = Math.Max(100, vWidth + pad.Left + pad.Right);
            int h = Math.Max(100, vHeight + pad.Top + pad.Bottom);
            return SetWindowPos(hWnd, zOrder, x, y, w, h, flags);
        }

        public static void GetPrimaryWorkspaceOffset(out int offX, out int offY)
        {
            offX = 0;
            offY = 0;
            POINT origin;
            origin.X = 0;
            origin.Y = 0;
            IntPtr hMon = MonitorFromPoint(origin, MONITOR_DEFAULTTOPRIMARY);
            MONITORINFO mi = new MONITORINFO();
            mi.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
            if (hMon != IntPtr.Zero && GetMonitorInfo(hMon, ref mi))
            {
                offX = mi.rcWork.Left - mi.rcMonitor.Left;
                offY = mi.rcWork.Top - mi.rcMonitor.Top;
            }
        }

        public static bool IsInMoveSize(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero || !IsWindow(hWnd)) return false;
            try
            {
                uint pid;
                uint tid = GetWindowThreadProcessId(hWnd, out pid);
                if (tid == 0) return false;
                GUITHREADINFO info = new GUITHREADINFO();
                info.cbSize = Marshal.SizeOf(typeof(GUITHREADINFO));
                if (GetGUIThreadInfo(tid, ref info))
                {
                    return info.hwndMoveSize == hWnd;
                }
            }
            catch { }
            return false;
        }

        public static bool RectEquals(RECT a, RECT b, int tol)
        {
            return Math.Abs(a.Left - b.Left) <= tol &&
                   Math.Abs(a.Top - b.Top) <= tol &&
                   Math.Abs(a.Right - b.Right) <= tol &&
                   Math.Abs(a.Bottom - b.Bottom) <= tol;
        }

        public static RECT GetWorkArea(IntPtr hWnd)
        {
            IntPtr hMon = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);
            MONITORINFO mi = new MONITORINFO();
            mi.cbSize = Marshal.SizeOf(typeof(MONITORINFO));
            if (hMon != IntPtr.Zero && GetMonitorInfo(hMon, ref mi))
            {
                return mi.rcWork;
            }
            RECT fallback;
            fallback.Left = 0; fallback.Top = 0;
            fallback.Right = (int)SystemParameters.WorkArea.Right;
            fallback.Bottom = (int)SystemParameters.WorkArea.Bottom;
            return fallback;
        }

        public static double GetScaleForWindow(IntPtr hWnd)
        {
            try
            {
                IntPtr hMon = MonitorFromWindow(hWnd, MONITOR_DEFAULTTONEAREST);
                if (hMon != IntPtr.Zero)
                {
                    uint dx, dy;
                    if (GetDpiForMonitor(hMon, 0, out dx, out dy) == 0 && dx >= 72)
                    {
                        return dx / 96.0;
                    }
                }
            }
            catch { }
            return 1.0;
        }
    }

    internal static class AcrobatZoomHelper
    {
        public const int AVZoomNoVary = 0;
        public const int AVZoomFitPage = 1;
        public const int AVZoomFitWidth = 2;

        private static readonly object ComLock = new object();

        private static void ReleaseCom(object obj)
        {
            if (obj != null)
            {
                try
                {
                    if (Marshal.IsComObject(obj))
                    {
                        Marshal.FinalReleaseComObject(obj);
                    }
                }
                catch { }
            }
        }

        private static object InvokeCom(object target, string methodName, object[] args)
        {
            return target.GetType().InvokeMember(
                methodName,
                System.Reflection.BindingFlags.InvokeMethod,
                null,
                target,
                args
            );
        }

        public static void EnsureFitWidthAndLockAsync(
            IntPtr acroHwnd,
            int targetAcroWidthPx,
            int cachedFittedWidthPx,
            int cachedFittedScale,
            string cachedFittedTitle,
            int delayMs,
            bool lockAfterFit,
            Func<bool> isStale,
            Action<int, int, int, string, bool> onCompleted)
        {
            if (acroHwnd == IntPtr.Zero) return;
            Thread t = new Thread(new ThreadStart(delegate
            {
                if (delayMs > 0) Thread.Sleep(delayMs);
                if (isStale != null && isStale()) return;
                int prevType = -1;
                int prevScale = 0;
                int finalScale = 0;
                string docTitle = "";
                bool ok = false;
                bool locked = false;
                lock (ComLock)
                {
                    if (isStale != null && isStale()) return;
                    if (!Native.IsWindow(acroHwnd) || !Native.IsWindowVisible(acroHwnd) || Native.IsIconic(acroHwnd))
                    {
                        return;
                    }
                    docTitle = Native.GetWindowTextStr(acroHwnd);
                    object app = null;
                    object av = null;
                    object pv = null;
                    try
                    {
                        Type comType = Type.GetTypeFromProgID("AcroExch.App");
                        if (comType == null) return;
                        app = Activator.CreateInstance(comType);
                        if (app == null) return;
                        av = InvokeCom(app, "GetActiveDoc", null);
                        if (av == null) return;
                        pv = InvokeCom(av, "GetAVPageView", null);
                        if (pv == null) return;

                        try { prevType = Convert.ToInt32(InvokeCom(pv, "GetZoomType", null)); } catch { prevType = -1; }
                        try { prevScale = Convert.ToInt32(InvokeCom(pv, "GetZoom", null)); } catch { prevScale = 0; }

                        // Fast path: if already locked at the exact fitted percentage for this width & document,
                        // skip ZoomTo completely so Acrobat does 0ms of redundant PDF re-layout/repaint!
                        if (lockAfterFit &&
                            prevType == AVZoomNoVary &&
                            cachedFittedScale >= 10 &&
                            prevScale == cachedFittedScale &&
                            targetAcroWidthPx > 0 &&
                            Math.Abs(targetAcroWidthPx - cachedFittedWidthPx) <= 6 &&
                            string.Equals(docTitle, cachedFittedTitle, StringComparison.Ordinal))
                        {
                            finalScale = prevScale;
                            locked = true;
                            ok = true;
                        }
                        else
                        {
                            if (prevType != AVZoomFitWidth)
                            {
                                InvokeCom(pv, "ZoomTo", new object[] { (short)AVZoomFitWidth, (short)0 });
                            }
                            try { finalScale = Convert.ToInt32(InvokeCom(pv, "GetZoom", null)); } catch { finalScale = prevScale; }
                            if (lockAfterFit && finalScale >= 10 && finalScale <= 6400)
                            {
                                InvokeCom(pv, "ZoomTo", new object[] { (short)AVZoomNoVary, (short)finalScale });
                                locked = true;
                            }
                            ok = true;
                        }
                    }
                    catch (Exception ex)
                    {
                        Logger.Error("AcrobatZoomHelper.EnsureFitWidthAndLockAsync failed: " + ex.Message);
                    }
                    finally
                    {
                        ReleaseCom(pv);
                        ReleaseCom(av);
                        ReleaseCom(app);
                        pv = null;
                        av = null;
                        app = null;
                    }
                }
                if (ok && onCompleted != null)
                {
                    try { onCompleted(prevType, prevScale, finalScale, docTitle, locked); } catch { }
                }
            }));
            t.IsBackground = true;
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
        }

        public static void LockCurrentZoomSync(IntPtr acroHwnd, int maxWaitMs)
        {
            if (acroHwnd == IntPtr.Zero) return;
            ManualResetEvent done = new ManualResetEvent(false);
            Thread t = new Thread(new ThreadStart(delegate
            {
                try
                {
                    lock (ComLock)
                    {
                        if (!Native.IsWindow(acroHwnd) || !Native.IsWindowVisible(acroHwnd) || Native.IsIconic(acroHwnd))
                        {
                            return;
                        }
                        object app = null;
                        object av = null;
                        object pv = null;
                        try
                        {
                            Type comType = Type.GetTypeFromProgID("AcroExch.App");
                            if (comType == null) return;
                            app = Activator.CreateInstance(comType);
                            if (app == null) return;
                            av = InvokeCom(app, "GetActiveDoc", null);
                            if (av == null) return;
                            pv = InvokeCom(av, "GetAVPageView", null);
                            if (pv == null) return;

                            int curType = -1;
                            int curZoom = 0;
                            try { curType = Convert.ToInt32(InvokeCom(pv, "GetZoomType", null)); } catch { curType = -1; }
                            try { curZoom = Convert.ToInt32(InvokeCom(pv, "GetZoom", null)); } catch { curZoom = 0; }

                            // Convert FitWidth to fixed zoom at the exact current scale (0 visual change, tile cache stays hot)
                            // so maximizing Acrobat expands cleanly in one motion without blowing up to ~160% or blanking out.
                            if (curType == AVZoomFitWidth && curZoom >= 10 && curZoom <= 6400)
                            {
                                InvokeCom(pv, "ZoomTo", new object[] { (short)AVZoomNoVary, (short)curZoom });
                            }
                        }
                        catch (Exception ex)
                        {
                            Logger.Error("AcrobatZoomHelper.LockCurrentZoomSync failed: " + ex.Message);
                        }
                        finally
                        {
                            ReleaseCom(pv);
                            ReleaseCom(av);
                            ReleaseCom(app);
                            pv = null;
                            av = null;
                            app = null;
                        }
                    }
                }
                finally
                {
                    try { done.Set(); } catch { }
                }
            }));
            t.IsBackground = true;
            t.SetApartmentState(ApartmentState.STA);
            t.Start();
            if (maxWaitMs > 0)
            {
                done.WaitOne(maxWaitMs);
            }
        }
    }

    internal sealed class HandleWindow : Window
    {
        private const int DEFAULT_SIDEBAR_WIDTH_DIP = 400;
        private const int MIN_SIDEBAR_WIDTH_DIP = 320;
        private const int MAX_SIDEBAR_WIDTH_DIP_CAP = 1200;
        private const int MIN_ACROBAT_WIDTH_DIP = 420;
        private const int HANDLE_BUTTON_DIP = 32;
        private const int HANDLE_SHADOW_MARGIN_DIP = 4;
        private const int HANDLE_WIDTH_DIP = HANDLE_BUTTON_DIP + HANDLE_SHADOW_MARGIN_DIP * 2;
        private const int HANDLE_HEIGHT_DIP = HANDLE_BUTTON_DIP + HANDLE_SHADOW_MARGIN_DIP * 2;
        private const int HANDLE_RAIL_CENTER_OFFSET_DIP = 25;
        private const string SIDEBAR_TITLE_KEY = "Gemini Office · PDF";
        private readonly string _hubBaseUrl;
        private readonly string _sidebarUrl;

        private sealed class DockState
        {
            public IntPtr Hwnd;
            public bool WasZoomed;
            public Native.WINDOWPLACEMENT SavedPlacement;
            public Native.RECT PreDockVisualRect;
            public Native.RECT PreDockWorkArea;

            public int GroupLeft;
            public int GroupTop;
            public int GroupRight;
            public int GroupBottom;

            public Native.RECT LastAppliedAcroVisual;
            public bool HasAppliedAcro;

            public bool HasSavedZoom;
            public int SavedZoomType;
            public int SavedZoomScale;
            public string SavedZoomTitle;
        }

        private enum MoveSizeKind
        {
            None,
            Sidebar,
            Acrobat
        }

        private readonly JavaScriptSerializer _json = new JavaScriptSerializer();
        private readonly string _profileDir;
        private readonly string _prefsFile;
        private readonly EventWaitHandle _openSignal;
        private readonly EventWaitHandle _toggleSignal;
        private readonly DispatcherTimer _syncTimer;
        private readonly DispatcherTimer _dragSyncTimer;
        private readonly Border _pillBorder;
        private readonly Viewbox _sparkleIcon;
        private readonly Viewbox _collapseIcon;
        private readonly Brush _collapsedBg;
        private readonly Brush _collapsedBorder;
        private readonly Brush _expandedBg;
        private readonly Brush _expandedHoverBg;
        private readonly Brush _expandedBorder;
        private bool _pillHovered = false;

        private readonly Dictionary<IntPtr, DockState> _dockedStates = new Dictionary<IntPtr, DockState>();
        private readonly Dictionary<IntPtr, Native.MARGIN> _framePaddingCache = new Dictionary<IntPtr, Native.MARGIN>();
        private readonly HashSet<IntPtr> _dwmSuppressedHwnds = new HashSet<IntPtr>();
        private readonly DispatcherTimer _dwmRestoreTimer;
        private readonly DispatcherTimer _pendingHideSbTimer;
        private readonly DispatcherTimer _contextHintTimer;
        private IntPtr _pendingHideSbHwnd = IntPtr.Zero;
        private IntPtr _lastObservedAcroHwnd = IntPtr.Zero;
        private string _lastObservedAcroTitle = "";
        private bool _hadObservedAcro = false;
        private string _pendingContextHintReason = "";
        private string _pendingContextHintTitle = "";

        private IntPtr _selfHwnd = IntPtr.Zero;
        private IntPtr _acroHwnd = IntPtr.Zero;
        private IntPtr _lastLoggedAcroHwnd = IntPtr.Zero;
        private IntPtr _sidebarHwnd = IntPtr.Zero;
        private IntPtr _iconBig = IntPtr.Zero;
        private IntPtr _iconSmall = IntPtr.Zero;
        private IntPtr _iconAppliedHwnd = IntPtr.Zero;
        private DateTime _lastIconApplyUtc = DateTime.MinValue;
        private Process _browserProc = null;
        private bool _sidebarExpanded = false;
        private bool _standaloneMode = false;
        private bool _isLaunchingSidebar = false;
        private DateTime _lastLaunchUtc = DateTime.MinValue;
        private int _savedWidthDip = DEFAULT_SIDEBAR_WIDTH_DIP;
        private bool _lastTopmostState = false;
        private bool _pillTopmostState = false;
        private bool _wasAcrobatHidden = false;
        private DateTime _justRestoredUntilUtc = DateTime.MinValue;
        private DateTime _suppressExternalDetectUntilUtc = DateTime.MinValue;
        private DateTime _pillLockUntilUtc = DateTime.MinValue;
        private DateTime _transitionSettleUntilUtc = DateTime.MinValue;
        private volatile bool _acrobatZoomIsLiveFitWidth = false;
        private Native.WinEventDelegate _winEventDelegate;
        private IntPtr _fgHook = IntPtr.Zero;
        private IntPtr _minHook = IntPtr.Zero;
        private IntPtr _moveSizeHook = IntPtr.Zero;
        private bool _shuttingDown = false;
        private Thread _sseThread;
        private HttpWebRequest _activeSseReq;
        private string _lastAppliedPosKey = "";
        private string _lastZPairKey = "";
        private IntPtr _lastForegroundHwnd = IntPtr.Zero;
        private Native.RECT _lastAppliedSbVisual;
        private bool _hasAppliedSb = false;
        private string _lastFitWidthTitle = "";
        private DateTime _lastFitWidthTriggerUtc = DateTime.MinValue;
        private int _cachedFittedAcroWidthPx = 0;
        private int _cachedFittedZoomScale = 0;
        private string _cachedFittedDocTitle = "";

        // Active user move/resize tracking
        private IntPtr _moveSizeHwnd = IntPtr.Zero;
        private MoveSizeKind _moveSizeKind = MoveSizeKind.None;
        private DateTime _moveSizeStartUtc = DateTime.MinValue;
        private Native.RECT _dragStartSbRect;
        private Native.RECT _dragStartAcroRect;
        private Native.RECT _lastDragSeenRect;
        private bool _dragDidResize = false;

        public HandleWindow(bool openOnStart, EventWaitHandle openSignal, EventWaitHandle toggleSignal, string hubBaseUrl)
        {
            _hubBaseUrl = string.IsNullOrEmpty(hubBaseUrl) ? "https://localhost:3443" : hubBaseUrl.TrimEnd('/');
            _sidebarUrl = _hubBaseUrl + "/taskpane.html?host=pdf";
            _openSignal = openSignal;
            _toggleSignal = toggleSignal;
            string stateDir = System.IO.Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
                ".gemini-office"
            );
            _profileDir = System.IO.Path.Combine(stateDir, "pdf-sidebar-profile");
            _prefsFile = System.IO.Path.Combine(stateDir, "pdf-sidebar-prefs.json");
            LoadPrefs();
            LoadCustomIcons();

            Title = "Gemini PDF Sidebar Handle";
            Width = HANDLE_WIDTH_DIP;
            Height = HANDLE_HEIGHT_DIP;
            WindowStyle = WindowStyle.None;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            ShowInTaskbar = false;
            ShowActivated = false;
            ResizeMode = ResizeMode.NoResize;
            Topmost = false;

            _collapsedBg = new LinearGradientBrush(
                Color.FromRgb(79, 70, 229),
                Color.FromRgb(37, 99, 235),
                new Point(0, 0),
                new Point(1, 1)
            );
            _collapsedBorder = new SolidColorBrush(Color.FromArgb(90, 255, 255, 255));
            _expandedBg = new SolidColorBrush(Color.FromRgb(238, 242, 255));
            _expandedHoverBg = new SolidColorBrush(Color.FromRgb(224, 231, 255));
            _expandedBorder = new SolidColorBrush(Color.FromRgb(165, 180, 252));

            _sparkleIcon = CreateSparkleIcon(18, Brushes.White);
            _collapseIcon = CreateCollapseIcon(17, new SolidColorBrush(Color.FromRgb(67, 56, 202)));

            _pillBorder = new Border
            {
                Width = HANDLE_BUTTON_DIP,
                Height = HANDLE_BUTTON_DIP,
                Margin = new Thickness(HANDLE_SHADOW_MARGIN_DIP),
                CornerRadius = new CornerRadius(8),
                Background = _collapsedBg,
                BorderBrush = _collapsedBorder,
                BorderThickness = new Thickness(1),
                Cursor = Cursors.Hand,
                SnapsToDevicePixels = true,
                ToolTip = "Gemini PDF 助手（点击并排展开，快捷键 Ctrl+Alt+G）",
                Effect = new DropShadowEffect
                {
                    BlurRadius = 7,
                    ShadowDepth = 1.5,
                    Opacity = 0.22,
                    Color = Color.FromRgb(15, 23, 42)
                },
                Child = _sparkleIcon
            };

            _pillBorder.MouseLeftButtonUp += delegate { ToggleSidebar(); };
            _pillBorder.MouseEnter += delegate
            {
                _pillHovered = true;
                ApplyPillAppearance();
            };
            _pillBorder.MouseLeave += delegate
            {
                _pillHovered = false;
                ApplyPillAppearance();
            };
            ApplyPillAppearance();

            ContextMenu menu = new ContextMenu();
            MenuItem miToggle = new MenuItem { Header = "展开 / 收起 PDF 侧边栏 (Ctrl+Alt+G)" };
            miToggle.Click += delegate { ToggleSidebar(); };
            MenuItem miReload = new MenuItem { Header = "刷新侧边栏页面" };
            miReload.Click += delegate { RefreshSidebar(); };
            MenuItem miExit = new MenuItem { Header = "退出 PDF 侧边栏伴侣" };
            miExit.Click += delegate { Application.Current.Shutdown(); };
            menu.Items.Add(miToggle);
            menu.Items.Add(miReload);
            menu.Items.Add(new Separator());
            menu.Items.Add(miExit);
            _pillBorder.ContextMenu = menu;

            Grid root = new Grid
            {
                Background = Brushes.Transparent
            };
            root.Children.Add(_pillBorder);
            Content = root;

            SourceInitialized += OnSourceInitialized;
            Closed += OnWindowClosed;

            _syncTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(80) };
            _syncTimer.Tick += OnSyncTick;
            _syncTimer.Start();

            _dragSyncTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(25) };
            _dragSyncTimer.Tick += OnDragSyncTick;

            _dwmRestoreTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(140) };
            _dwmRestoreTimer.Tick += OnDwmRestoreTick;

            _pendingHideSbTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(60) };
            _pendingHideSbTimer.Tick += OnPendingHideSbTick;

            _contextHintTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(180) };
            _contextHintTimer.Tick += OnContextHintTick;

            StartSignalWatcher();
            StartSseFocusListener();

            if (openOnStart)
            {
                Dispatcher.BeginInvoke(new Action(delegate { ShowSidebar(); }), DispatcherPriority.Background);
            }
            else
            {
                Dispatcher.BeginInvoke(new Action(AdoptVisibleSidebarIfPresent), DispatcherPriority.Background);
            }
        }

        private void SuppressDwmTransitionsBriefly(IntPtr h1, IntPtr h2)
        {
            if (h1 != IntPtr.Zero && Native.IsWindow(h1))
            {
                Native.SetDwmTransitionsDisabled(h1, true);
                _dwmSuppressedHwnds.Add(h1);
            }
            if (h2 != IntPtr.Zero && Native.IsWindow(h2))
            {
                Native.SetDwmTransitionsDisabled(h2, true);
                _dwmSuppressedHwnds.Add(h2);
            }
            _dwmRestoreTimer.Stop();
            _dwmRestoreTimer.Start();
        }

        private void RestoreAllDwmTransitions()
        {
            _dwmRestoreTimer.Stop();
            if (_dwmSuppressedHwnds.Count == 0) return;
            foreach (IntPtr h in _dwmSuppressedHwnds)
            {
                Native.SetDwmTransitionsDisabled(h, false);
            }
            _dwmSuppressedHwnds.Clear();
        }

        private void OnDwmRestoreTick(object sender, EventArgs e)
        {
            RestoreAllDwmTransitions();
        }

        private void CancelPendingHideSb()
        {
            _pendingHideSbTimer.Stop();
            _pendingHideSbHwnd = IntPtr.Zero;
        }

        private void OnPendingHideSbTick(object sender, EventArgs e)
        {
            _pendingHideSbTimer.Stop();
            IntPtr h = _pendingHideSbHwnd;
            _pendingHideSbHwnd = IntPtr.Zero;
            if (_sidebarExpanded || h == IntPtr.Zero || !Native.IsWindow(h)) return;
            if (Native.IsWindowVisible(h))
            {
                SuppressDwmTransitionsBriefly(IntPtr.Zero, h);
                Native.ShowWindow(h, Native.SW_HIDE);
            }
        }

        private bool IsHubPdfPinnedQuick()
        {
            try
            {
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(_hubBaseUrl + "/api/pdf/active");
                req.Method = "GET";
                req.Timeout = 450;
                req.ReadWriteTimeout = 450;
                req.Proxy = null;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream s = resp.GetResponseStream())
                {
                    if (s == null) return false;
                    using (StreamReader sr = new StreamReader(s, Encoding.UTF8))
                    {
                        string body = sr.ReadToEnd();
                        return body != null && body.IndexOf("\"pinned\":true", StringComparison.OrdinalIgnoreCase) >= 0;
                    }
                }
            }
            catch
            {
                return false;
            }
        }

        private void OnContextHintTick(object sender, EventArgs e)
        {
            _contextHintTimer.Stop();
            if (_shuttingDown) return;
            string reason = _pendingContextHintReason;
            string title = _pendingContextHintTitle;
            _pendingContextHintReason = "";
            _pendingContextHintTitle = "";
            if (string.IsNullOrEmpty(reason)) return;
            PostPdfContextHintAsync(reason, title);
        }

        private void SchedulePdfContextHint(string reason, string windowTitle, bool immediate)
        {
            if (_shuttingDown) return;
            if (FindSidebarWindow() == IntPtr.Zero) return;
            if (immediate)
            {
                _contextHintTimer.Stop();
                _pendingContextHintReason = "";
                _pendingContextHintTitle = "";
                PostPdfContextHintAsync(reason, windowTitle ?? "");
                return;
            }
            _pendingContextHintReason = reason;
            _pendingContextHintTitle = windowTitle ?? "";
            _contextHintTimer.Stop();
            _contextHintTimer.Start();
        }

        private void PostPdfContextHintAsync(string reason, string windowTitle)
        {
            string url = _hubBaseUrl + "/api/pdf/context-hint";
            ThreadPool.QueueUserWorkItem(delegate
            {
                if (_shuttingDown) return;
                try
                {
                    JavaScriptSerializer serializer = new JavaScriptSerializer();
                    Dictionary<string, object> payload = new Dictionary<string, object>();
                    payload["reason"] = reason ?? "unknown";
                    payload["windowTitle"] = windowTitle ?? "";
                    byte[] bytes = Encoding.UTF8.GetBytes(serializer.Serialize(payload));
                    HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                    req.Method = "POST";
                    req.ContentType = "application/json; charset=utf-8";
                    req.ContentLength = bytes.Length;
                    req.Timeout = 1500;
                    req.ReadWriteTimeout = 1500;
                    req.Proxy = null;
                    using (Stream rs = req.GetRequestStream())
                    {
                        rs.Write(bytes, 0, bytes.Length);
                    }
                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse()) { }
                }
                catch { }
            });
        }

        private void ObserveAcrobatContextChange(IntPtr acroHwnd)
        {
            if (acroHwnd == IntPtr.Zero || !Native.IsWindow(acroHwnd))
            {
                if (_hadObservedAcro)
                {
                    _hadObservedAcro = false;
                    _lastObservedAcroHwnd = IntPtr.Zero;
                    _lastObservedAcroTitle = "";
                    SchedulePdfContextHint("acrobat_closed", "", false);
                }
                return;
            }
            if (Native.IsIconic(acroHwnd)) return;
            string curTitle = Native.GetWindowTextStr(acroHwnd) ?? "";
            if (!_hadObservedAcro ||
                acroHwnd != _lastObservedAcroHwnd ||
                !string.Equals(curTitle, _lastObservedAcroTitle, StringComparison.Ordinal))
            {
                bool wasObserved = _hadObservedAcro;
                _hadObservedAcro = true;
                _lastObservedAcroHwnd = acroHwnd;
                _lastObservedAcroTitle = curTitle;
                SchedulePdfContextHint(wasObserved ? "acrobat_doc_changed" : "acrobat_opened", curTitle, false);
            }
        }

        private void AdoptVisibleSidebarIfPresent()
        {
            if (_shuttingDown || _sidebarExpanded) return;
            IntPtr sb = FindSidebarWindow();
            IntPtr acro = FindActiveAcrobatWindow();
            if (sb != IntPtr.Zero && Native.IsWindowVisible(sb) && !Native.IsIconic(sb) &&
                acro != IntPtr.Zero && Native.IsWindowVisible(acro) && !Native.IsIconic(acro))
            {
                _acroHwnd = acro;
                _sidebarExpanded = true;
                _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(400);
                double scale = Native.GetScaleForWindow(acro);
                Native.RECT curSb = Native.GetVisualRect(sb);
                if (curSb.Width >= GetMinSidebarWidthPx(scale))
                {
                    int curDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, Math.Min(MAX_SIDEBAR_WIDTH_DIP_CAP, (int)Math.Round(curSb.Width / scale)));
                    _savedWidthDip = curDip;
                }
                UpdatePillVisual();
                PositionWindows(true);
                DockState adoptedState;
                if (_dockedStates.TryGetValue(acro, out adoptedState) && !adoptedState.WasZoomed)
                {
                    Native.RECT work = Native.GetWorkArea(acro);
                    Native.RECT acroVis = Native.GetVisualRect(acro);
                    if (acroVis.Left <= work.Left + 12 &&
                        acroVis.Top <= work.Top + 12 &&
                        acroVis.Bottom >= work.Bottom - 12 &&
                        curSb.Right >= work.Right - 20)
                    {
                        adoptedState.WasZoomed = true;
                    }
                }
                Logger.Info("Adopted already-visible PDF sidebar window into docked mode.");
                TriggerFitWidthForAcrobat(acro, false, true, 80);
            }
        }

        private long _fitWidthGeneration = 0;

        private void TriggerFitWidthForAcrobat(IntPtr acroHwnd, bool captureSavedZoom, bool lockAfterFit, int delayMs)
        {
            if (acroHwnd == IntPtr.Zero || !Native.IsWindow(acroHwnd) || !Native.IsWindowVisible(acroHwnd) || Native.IsIconic(acroHwnd))
            {
                return;
            }
            DateTime now = DateTime.UtcNow;
            // Never drop a post-drag lockAfterFit=true request due to a prior lockAfterFit=false live drag tick
            if (!captureSavedZoom && !lockAfterFit && (now - _lastFitWidthTriggerUtc).TotalMilliseconds < 150)
            {
                return;
            }
            if (!captureSavedZoom && lockAfterFit && !_acrobatZoomIsLiveFitWidth && (now - _lastFitWidthTriggerUtc).TotalMilliseconds < 150)
            {
                return;
            }
            _lastFitWidthTriggerUtc = now;
            _lastFitWidthTitle = Native.GetWindowTextStr(acroHwnd);
            if (!lockAfterFit)
            {
                _acrobatZoomIsLiveFitWidth = true;
            }

            long myGen = Interlocked.Increment(ref _fitWidthGeneration);
            int targetW = Native.GetVisualRect(acroHwnd).Width;
            int cachedW = _cachedFittedAcroWidthPx;
            int cachedScale = _cachedFittedZoomScale;
            string cachedTitle = _cachedFittedDocTitle;

            AcrobatZoomHelper.EnsureFitWidthAndLockAsync(
                acroHwnd,
                targetW,
                cachedW,
                cachedScale,
                cachedTitle,
                delayMs,
                lockAfterFit,
                delegate { return Interlocked.Read(ref _fitWidthGeneration) != myGen; },
                delegate(int prevType, int prevScale, int finalScale, string docTitle, bool locked)
                {
                    if (Interlocked.Read(ref _fitWidthGeneration) != myGen) return;
                    _acrobatZoomIsLiveFitWidth = !locked;
                    Dispatcher.BeginInvoke(new Action(delegate
                    {
                        if (Interlocked.Read(ref _fitWidthGeneration) != myGen) return;
                        if (locked && finalScale >= 10)
                        {
                            _cachedFittedAcroWidthPx = Native.IsWindow(acroHwnd) ? Native.GetVisualRect(acroHwnd).Width : targetW;
                            _cachedFittedZoomScale = finalScale;
                            _cachedFittedDocTitle = docTitle;
                        }
                        if (!captureSavedZoom) return;
                        DockState st;
                        if (_dockedStates.TryGetValue(acroHwnd, out st) && !st.HasSavedZoom && prevType >= 0)
                        {
                            st.HasSavedZoom = true;
                            st.SavedZoomType = prevType;
                            st.SavedZoomScale = prevScale;
                            st.SavedZoomTitle = docTitle;
                        }
                    }));
                }
            );
        }

        private static int GetMinSidebarWidthPx(double scale)
        {
            return (int)Math.Round(MIN_SIDEBAR_WIDTH_DIP * scale);
        }

        private static int GetMinAcrobatWidthPx(double scale)
        {
            return (int)Math.Round(MIN_ACROBAT_WIDTH_DIP * scale);
        }

        private static int GetMaxSidebarWidthPx(Native.RECT work, double scale)
        {
            int minSb = GetMinSidebarWidthPx(scale);
            int minAcro = GetMinAcrobatWidthPx(scale);
            int byAcroMin = work.Width - minAcro;
            int byRatio = (int)Math.Round(work.Width * 0.65);
            int byCap = (int)Math.Round(MAX_SIDEBAR_WIDTH_DIP_CAP * scale);
            int maxW = Math.Min(byCap, Math.Min(byRatio, byAcroMin));
            return Math.Max(minSb, maxW);
        }

        private Native.MARGIN GetCachedFramePadding(IntPtr hWnd)
        {
            Native.MARGIN pad = Native.GetFramePadding(hWnd);
            bool hasNonZero = (pad.Left > 0 || pad.Top > 0 || pad.Right > 0 || pad.Bottom > 0);
            if (hasNonZero && Native.IsWindowVisible(hWnd) && !Native.IsIconic(hWnd) && !Native.IsZoomed(hWnd))
            {
                _framePaddingCache[hWnd] = pad;
                return pad;
            }
            if (!hasNonZero && _framePaddingCache.ContainsKey(hWnd))
            {
                return _framePaddingCache[hWnd];
            }
            return pad;
        }

        private bool SetVisualRectCached(IntPtr hWnd, int vLeft, int vTop, int vWidth, int vHeight, IntPtr zOrder, uint flags)
        {
            Native.MARGIN pad = GetCachedFramePadding(hWnd);
            int x = vLeft - pad.Left;
            int y = vTop - pad.Top;
            int w = Math.Max(100, vWidth + pad.Left + pad.Right);
            int h = Math.Max(100, vHeight + pad.Top + pad.Bottom);
            return Native.SetWindowPos(hWnd, zOrder, x, y, w, h, flags);
        }

        private void UnmaximizeWindowToVisualRect(IntPtr hWnd, Native.RECT targetVisual, double scale, bool activate)
        {
            if (hWnd == IntPtr.Zero || !Native.IsWindow(hWnd)) return;
            Native.WINDOWPLACEMENT wp = new Native.WINDOWPLACEMENT();
            wp.length = Marshal.SizeOf(typeof(Native.WINDOWPLACEMENT));
            if (Native.GetWindowPlacement(hWnd, ref wp))
            {
                Native.MARGIN pad;
                if (_framePaddingCache.ContainsKey(hWnd))
                {
                    pad = _framePaddingCache[hWnd];
                }
                else
                {
                    int est = (int)Math.Round(7 * scale);
                    pad = new Native.MARGIN { Left = est, Top = 0, Right = est, Bottom = est };
                }
                int offX;
                int offY;
                Native.GetPrimaryWorkspaceOffset(out offX, out offY);
                wp.showCmd = activate ? Native.SW_SHOWNORMAL : Native.SW_SHOWNOACTIVATE;
                wp.rcNormalPosition.Left = (targetVisual.Left - pad.Left) - offX;
                wp.rcNormalPosition.Top = (targetVisual.Top - pad.Top) - offY;
                wp.rcNormalPosition.Right = (targetVisual.Right + pad.Right) - offX;
                wp.rcNormalPosition.Bottom = (targetVisual.Bottom + pad.Bottom) - offY;
                Native.SetWindowPlacement(hWnd, ref wp);
            }
            else
            {
                Native.ShowWindow(hWnd, Native.SW_RESTORE);
            }

            // Immediately refine using the actual normal-state DWM frame padding
            SetVisualRectCached(
                hWnd,
                targetVisual.Left,
                targetVisual.Top,
                targetVisual.Width,
                targetVisual.Height,
                IntPtr.Zero,
                Native.SWP_NOACTIVATE | Native.SWP_NOZORDER
            );
            Native.RECT actual = Native.GetVisualRect(hWnd);
            if (!Native.RectEquals(actual, targetVisual, 2))
            {
                SetVisualRectCached(
                    hWnd,
                    targetVisual.Left,
                    targetVisual.Top,
                    targetVisual.Width,
                    targetVisual.Height,
                    IntPtr.Zero,
                    Native.SWP_NOACTIVATE | Native.SWP_NOZORDER
                );
            }
        }

        private void LoadCustomIcons()
        {
            try
            {
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                string[] candidates = new string[]
                {
                    System.IO.Path.Combine(exeDir, "pdf-sidebar-icon.ico"),
                    System.IO.Path.GetFullPath(System.IO.Path.Combine(exeDir, @"..\..\..\packages\addin\public\assets\pdf-sidebar-icon.ico")),
                    System.IO.Path.GetFullPath(System.IO.Path.Combine(exeDir, @"..\..\..\packages\addin\dist\assets\pdf-sidebar-icon.ico"))
                };
                string icoPath = null;
                for (int i = 0; i < candidates.Length; i++)
                {
                    if (File.Exists(candidates[i]))
                    {
                        icoPath = candidates[i];
                        break;
                    }
                }
                if (string.IsNullOrEmpty(icoPath)) return;
                _iconBig = Native.LoadImage(IntPtr.Zero, icoPath, Native.IMAGE_ICON, 64, 64, Native.LR_LOADFROMFILE);
                _iconSmall = Native.LoadImage(IntPtr.Zero, icoPath, Native.IMAGE_ICON, 32, 32, Native.LR_LOADFROMFILE);
                Logger.Info("Loaded custom PDF sidebar icon: " + icoPath);
            }
            catch (Exception ex)
            {
                Logger.Error("LoadCustomIcons failed: " + ex.Message);
            }
        }

        private void ApplyCustomIconToSidebar(IntPtr sb)
        {
            if (sb == IntPtr.Zero || (_iconBig == IntPtr.Zero && _iconSmall == IntPtr.Zero)) return;
            // Re-apply once briefly after initial launch in case Edge updates its favicon late on page load
            if (sb == _iconAppliedHwnd && (DateTime.UtcNow - _lastIconApplyUtc).TotalSeconds < 4) return;
            if (sb == _iconAppliedHwnd && (DateTime.UtcNow - _lastIconApplyUtc).TotalSeconds > 12) return;
            try
            {
                if (_iconBig != IntPtr.Zero) Native.SendMessage(sb, Native.WM_SETICON, new IntPtr(Native.ICON_BIG), _iconBig);
                if (_iconSmall != IntPtr.Zero) Native.SendMessage(sb, Native.WM_SETICON, new IntPtr(Native.ICON_SMALL), _iconSmall);
                _iconAppliedHwnd = sb;
                _lastIconApplyUtc = DateTime.UtcNow;
            }
            catch { }
        }

        private void ApplyNoActivateStyle()
        {
            if (_selfHwnd == IntPtr.Zero) return;
            int exStyle = Native.GetWindowLong(_selfHwnd, Native.GWL_EXSTYLE);
            Native.SetWindowLong(_selfHwnd, Native.GWL_EXSTYLE, exStyle | Native.WS_EX_TOOLWINDOW | Native.WS_EX_NOACTIVATE);
        }

        private void OnSourceInitialized(object sender, EventArgs e)
        {
            WindowInteropHelper helper = new WindowInteropHelper(this);
            _selfHwnd = helper.Handle;
            ApplyNoActivateStyle();

            HwndSource src = HwndSource.FromHwnd(_selfHwnd);
            if (src != null) src.AddHook(WndProc);

            bool ok = Native.RegisterHotKey(_selfHwnd, Native.HOTKEY_ID, Native.MOD_CONTROL | Native.MOD_ALT, Native.VK_G);
            Logger.Info("RegisterHotKey Ctrl+Alt+G: " + ok);

            _winEventDelegate = new Native.WinEventDelegate(OnWinEvent);
            uint hookFlags = Native.WINEVENT_OUTOFCONTEXT | Native.WINEVENT_SKIPOWNPROCESS;
            _fgHook = Native.SetWinEventHook(Native.EVENT_SYSTEM_FOREGROUND, Native.EVENT_SYSTEM_FOREGROUND, IntPtr.Zero, _winEventDelegate, 0, 0, hookFlags);
            _minHook = Native.SetWinEventHook(Native.EVENT_SYSTEM_MINIMIZESTART, Native.EVENT_SYSTEM_MINIMIZEEND, IntPtr.Zero, _winEventDelegate, 0, 0, hookFlags);
            _moveSizeHook = Native.SetWinEventHook(Native.EVENT_SYSTEM_MOVESIZESTART, Native.EVENT_SYSTEM_MOVESIZEEND, IntPtr.Zero, _winEventDelegate, 0, 0, hookFlags);
        }

        private void OnWinEvent(IntPtr hWinEventHook, uint eventType, IntPtr hwnd, int idObject, int idChild, uint dwEventThread, uint dwmsEventTime)
        {
            if (_shuttingDown) return;
            if (idObject != 0) return;
            if (eventType == Native.EVENT_SYSTEM_MOVESIZESTART)
            {
                Dispatcher.BeginInvoke(new Action(delegate { HandleMoveSizeStart(hwnd); }), DispatcherPriority.Send);
                return;
            }
            if (eventType == Native.EVENT_SYSTEM_MOVESIZEEND)
            {
                Dispatcher.BeginInvoke(new Action(delegate { HandleMoveSizeEnd(hwnd); }), DispatcherPriority.Send);
                return;
            }
            Dispatcher.BeginInvoke(new Action(SyncNow), DispatcherPriority.Send);
        }

        private void ShowPillAt(IntPtr zOrder, int x, int y, int w, int h, double scale)
        {
            if (!IsVisible)
            {
                Opacity = 0;
                Show();
                ApplyNoActivateStyle();
                UpdateLayout();
            }
            if (_selfHwnd != IntPtr.Zero)
            {
                Native.SetWindowPos(_selfHwnd, zOrder, x, y, w, h, Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW);
            }
            Opacity = 1;
            if (_acroHwnd != _lastLoggedAcroHwnd)
            {
                _lastLoggedAcroHwnd = _acroHwnd;
                Logger.Info(string.Format(
                    "Attached to Acrobat hwnd=0x{0:X} pill=({1},{2},{3}x{4}) scale={5:F2}",
                    _acroHwnd.ToInt64(), x, y, w, h, scale
                ));
            }
        }

        private void HidePill()
        {
            if (IsVisible)
            {
                Hide();
            }
            _lastLoggedAcroHwnd = IntPtr.Zero;
        }

        private IntPtr WndProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            if (msg == Native.WM_HOTKEY && wParam.ToInt32() == Native.HOTKEY_ID)
            {
                ToggleSidebar();
                handled = true;
            }
            return IntPtr.Zero;
        }

        private void LoadPrefs()
        {
            try
            {
                if (!File.Exists(_prefsFile)) return;
                Dictionary<string, object> d = _json.Deserialize<Dictionary<string, object>>(File.ReadAllText(_prefsFile, Encoding.UTF8));
                if (d != null && d.ContainsKey("widthDip"))
                {
                    int w = Convert.ToInt32(d["widthDip"]);
                    if (w >= MIN_SIDEBAR_WIDTH_DIP && w <= MAX_SIDEBAR_WIDTH_DIP_CAP) _savedWidthDip = w;
                }
            }
            catch { }
        }

        private void SavePrefs()
        {
            try
            {
                string dir = System.IO.Path.GetDirectoryName(_prefsFile);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                Dictionary<string, object> d = new Dictionary<string, object>();
                d["widthDip"] = _savedWidthDip;
                File.WriteAllText(_prefsFile, _json.Serialize(d), Encoding.UTF8);
            }
            catch { }
        }

        private void StartSignalWatcher()
        {
            Thread t = new Thread(new ThreadStart(delegate
            {
                WaitHandle[] handles = new WaitHandle[] { _openSignal, _toggleSignal };
                while (!_shuttingDown)
                {
                    int idx = WaitHandle.WaitAny(handles, 500);
                    if (_shuttingDown) break;
                    if (idx == 0)
                    {
                        Dispatcher.BeginInvoke(new Action(ShowSidebar));
                    }
                    else if (idx == 1)
                    {
                        Dispatcher.BeginInvoke(new Action(ToggleSidebar));
                    }
                }
            }));
            t.IsBackground = true;
            t.Start();
        }

        private void StartSseFocusListener()
        {
            _sseThread = new Thread(new ThreadStart(delegate
            {
                int backoffMs = 1000;
                while (!_shuttingDown)
                {
                    try
                    {
                        string url = _hubBaseUrl + "/api/selection/events";
                        HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                        req.Method = "GET";
                        req.Accept = "text/event-stream";
                        req.KeepAlive = true;
                        req.Timeout = 15000;
                        req.ReadWriteTimeout = 60000;
                        req.Proxy = null;
                        _activeSseReq = req;

                        using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                        using (Stream stream = resp.GetResponseStream())
                        using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                        {
                            backoffMs = 1000;
                            string curEvent = "";
                            StringBuilder dataBuf = new StringBuilder();
                            while (!_shuttingDown)
                            {
                                string line = reader.ReadLine();
                                if (line == null) break;
                                if (line.Length == 0)
                                {
                                    if (string.Equals(curEvent, "focus_taskpane", StringComparison.OrdinalIgnoreCase))
                                    {
                                        string payload = dataBuf.ToString();
                                        if (payload.IndexOf("\"pdf\"", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            bool expandOnly = payload.IndexOf("\"expandOnly\":true", StringComparison.OrdinalIgnoreCase) >= 0;
                                            Dispatcher.BeginInvoke(new Action(delegate
                                            {
                                                if (expandOnly && _sidebarExpanded)
                                                {
                                                    IntPtr sb = FindSidebarWindow();
                                                    if (sb != IntPtr.Zero && Native.IsWindowVisible(sb) && !Native.IsIconic(sb))
                                                    {
                                                        return;
                                                    }
                                                }
                                                ShowSidebar();
                                            }));
                                        }
                                    }
                                    curEvent = "";
                                    dataBuf.Clear();
                                }
                                else if (line.StartsWith("event:"))
                                {
                                    curEvent = line.Substring(6).Trim();
                                }
                                else if (line.StartsWith("data:"))
                                {
                                    if (dataBuf.Length > 0) dataBuf.Append('\n');
                                    dataBuf.Append(line.Substring(5).Trim());
                                }
                            }
                        }
                    }
                    catch
                    {
                        if (_shuttingDown) break;
                    }
                    finally
                    {
                        _activeSseReq = null;
                    }
                    if (!_shuttingDown)
                    {
                        Thread.Sleep(backoffMs);
                        backoffMs = Math.Min(10000, backoffMs * 2);
                    }
                }
            }));
            _sseThread.IsBackground = true;
            _sseThread.Start();
        }

        private static string FindBrowserExe()
        {
            string[] candidates = new string[]
            {
                @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
                @"C:\Program Files\Google\Chrome\Application\chrome.exe",
                @"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
            };
            for (int i = 0; i < candidates.Length; i++)
            {
                if (File.Exists(candidates[i])) return candidates[i];
            }
            return null;
        }

        private IntPtr FindActiveAcrobatWindow()
        {
            IntPtr fg = Native.GetForegroundWindow();
            if (IsAcrobatMainWindow(fg)) return fg;

            if (_acroHwnd != IntPtr.Zero && IsAcrobatMainWindow(_acroHwnd))
            {
                return _acroHwnd;
            }

            IntPtr found = IntPtr.Zero;
            Native.EnumWindows(delegate(IntPtr h, IntPtr lp)
            {
                if (!IsAcrobatMainWindow(h)) return true;
                found = h;
                return false;
            }, IntPtr.Zero);
            return found;
        }

        private static bool IsAcrobatMainWindow(IntPtr hWnd)
        {
            if (hWnd == IntPtr.Zero || !Native.IsWindow(hWnd) || !Native.IsWindowVisible(hWnd) || Native.IsCloaked(hWnd))
            {
                return false;
            }
            string cls = Native.GetClassNameStr(hWnd);
            if (!string.Equals(cls, "AcrobatSDIWindow", StringComparison.OrdinalIgnoreCase)) return false;
            uint pid;
            Native.GetWindowThreadProcessId(hWnd, out pid);
            if (pid == 0) return false;
            try
            {
                using (Process p = Process.GetProcessById((int)pid))
                {
                    string name = (p.ProcessName ?? "").ToUpperInvariant();
                    return name == "ACROBAT" || name == "ACRORD32";
                }
            }
            catch { return false; }
        }

        private string GetHubHostPortHint()
        {
            try
            {
                Uri u = new Uri(_hubBaseUrl);
                return u.Authority;
            }
            catch
            {
                return "localhost:3443";
            }
        }

        private IntPtr FindSidebarWindow()
        {
            string hubHint = GetHubHostPortHint();
            if (_sidebarHwnd != IntPtr.Zero && Native.IsWindow(_sidebarHwnd))
            {
                string t = Native.GetWindowTextStr(_sidebarHwnd);
                if (!string.IsNullOrEmpty(t) &&
                    (t.IndexOf(SIDEBAR_TITLE_KEY, StringComparison.OrdinalIgnoreCase) >= 0 ||
                     (_isLaunchingSidebar && t.IndexOf(hubHint, StringComparison.OrdinalIgnoreCase) >= 0)))
                {
                    return _sidebarHwnd;
                }
            }

            IntPtr matched = IntPtr.Zero;
            Native.EnumWindows(delegate(IntPtr h, IntPtr lp)
            {
                if (h == _selfHwnd) return true;
                if (!Native.IsWindow(h)) return true;
                string cls = Native.GetClassNameStr(h);
                if (!string.Equals(cls, "Chrome_WidgetWin_1", StringComparison.OrdinalIgnoreCase)) return true;
                string title = Native.GetWindowTextStr(h);
                if (!string.IsNullOrEmpty(title) &&
                    (title.IndexOf(SIDEBAR_TITLE_KEY, StringComparison.OrdinalIgnoreCase) >= 0 ||
                     (_isLaunchingSidebar && title.IndexOf(hubHint, StringComparison.OrdinalIgnoreCase) >= 0)))
                {
                    matched = h;
                    return false;
                }
                return true;
            }, IntPtr.Zero);
            _sidebarHwnd = matched;
            return matched;
        }

        private DockState EnsureDockState(IntPtr acro, int sbWidthPx)
        {
            if (acro == IntPtr.Zero || !Native.IsWindow(acro) || Native.IsIconic(acro)) return null;
            DockState existing;
            if (_dockedStates.TryGetValue(acro, out existing))
            {
                return existing;
            }

            double scale = Native.GetScaleForWindow(acro);
            Native.RECT work = Native.GetWorkArea(acro);
            Native.RECT origVis = Native.GetVisualRect(acro);
            // Clamp captured visual rect to the monitor work area so minor frame-padding drift never accumulates
            if (origVis.Left < work.Left || origVis.Left - work.Left <= 16) origVis.Left = work.Left;
            if (origVis.Top < work.Top || origVis.Top - work.Top <= 16) origVis.Top = work.Top;
            if (origVis.Right > work.Right || work.Right - origVis.Right <= 16) origVis.Right = work.Right;
            if (origVis.Bottom > work.Bottom || work.Bottom - origVis.Bottom <= 16) origVis.Bottom = work.Bottom;
            bool wasZoomed = Native.IsZoomed(acro);
            Native.WINDOWPLACEMENT wp = new Native.WINDOWPLACEMENT();
            wp.length = Marshal.SizeOf(typeof(Native.WINDOWPLACEMENT));
            Native.GetWindowPlacement(acro, ref wp);

            int minAcro = GetMinAcrobatWidthPx(scale);
            int minH = (int)Math.Round(360 * scale);
            int clampedSb = Math.Max(GetMinSidebarWidthPx(scale), Math.Min(GetMaxSidebarWidthPx(work, scale), sbWidthPx));

            if (!wasZoomed)
            {
                int tol = (int)Math.Round(48 * scale);
                int gapRight = work.Right - origVis.Right;
                bool fullHeight = origVis.Top == work.Top && origVis.Bottom == work.Bottom;
                bool flushLeft = origVis.Left == work.Left;
                if (fullHeight && flushLeft && gapRight > 0 &&
                    (Math.Abs(gapRight - clampedSb) <= tol || Math.Abs(gapRight - sbWidthPx) <= tol))
                {
                    Logger.Info(string.Format(
                        "Acrobat hwnd=0x{0:X} pre-dock rect looks like leftover docked size (gap={1}px, sb={2}px); treating as maximized",
                        acro.ToInt64(), gapRight, clampedSb
                    ));
                    wasZoomed = true;
                    origVis = work;
                }
            }

            DockState st = new DockState();
            st.Hwnd = acro;
            st.WasZoomed = wasZoomed;
            st.SavedPlacement = wp;
            st.PreDockVisualRect = origVis;
            st.PreDockWorkArea = work;

            if (wasZoomed)
            {
                st.GroupLeft = work.Left;
                st.GroupTop = work.Top;
                st.GroupRight = work.Right;
                st.GroupBottom = work.Bottom;
            }
            else
            {
                int gTop = Math.Max(work.Top, origVis.Top);
                int gBottom = Math.Min(work.Bottom, origVis.Bottom);
                if (gTop - work.Top <= 12) gTop = work.Top;
                if (work.Bottom - gBottom <= 12) gBottom = work.Bottom;
                if (gBottom - gTop < minH)
                {
                    gTop = work.Top;
                    gBottom = work.Bottom;
                }
                int gRight = Math.Min(work.Right, origVis.Right + clampedSb);
                if (work.Right - gRight <= 20)
                {
                    gRight = work.Right;
                }
                int splitX = gRight - clampedSb;
                int effectiveMinAcro = Math.Min(minAcro, Math.Max((int)Math.Round(300 * scale), origVis.Width));
                int gLeft = Math.Max(work.Left, Math.Min(origVis.Left, splitX - effectiveMinAcro));
                if (gLeft - work.Left <= 12)
                {
                    gLeft = work.Left;
                }
                if (gRight - gLeft < effectiveMinAcro + clampedSb)
                {
                    gRight = Math.Min(work.Right, gLeft + effectiveMinAcro + clampedSb);
                    gLeft = Math.Max(work.Left, gRight - (effectiveMinAcro + clampedSb));
                }
                st.GroupLeft = gLeft;
                st.GroupTop = gTop;
                st.GroupRight = gRight;
                st.GroupBottom = gBottom;
            }

            _dockedStates[acro] = st;
            Logger.Info(string.Format(
                "Captured dock state for Acrobat hwnd=0x{0:X} wasZoomed={1} orig=({2},{3},{4}x{5}) group=({6},{7},{8}x{9})",
                acro.ToInt64(),
                wasZoomed,
                origVis.Left, origVis.Top, origVis.Width, origVis.Height,
                st.GroupLeft, st.GroupTop, st.GroupRight - st.GroupLeft, st.GroupBottom - st.GroupTop
            ));
            return st;
        }

        private void ComputeDockedRects(DockState st, Native.RECT work, double scale, int desiredSbWidthPx, out Native.RECT acroTarget, out Native.RECT sbTarget)
        {
            int minSb = GetMinSidebarWidthPx(scale);
            int maxSb = GetMaxSidebarWidthPx(work, scale);
            int minAcro = GetMinAcrobatWidthPx(scale);
            int minH = (int)Math.Round(360 * scale);

            int sbW = Math.Max(minSb, Math.Min(maxSb, desiredSbWidthPx));

            int gTop = Math.Max(work.Top, Math.Min(work.Bottom - minH, st.GroupTop));
            int gBottom = Math.Min(work.Bottom, Math.Max(gTop + minH, st.GroupBottom));
            int gRight = Math.Min(work.Right, Math.Max(work.Left + sbW, st.GroupRight));
            int splitX = gRight - sbW;

            int effectiveMinAcro = st.WasZoomed
                ? minAcro
                : Math.Min(minAcro, Math.Max((int)Math.Round(300 * scale), st.PreDockVisualRect.Width));

            int gLeft = Math.Max(work.Left, Math.Min(st.GroupLeft, splitX - effectiveMinAcro));
            if (splitX - gLeft < effectiveMinAcro)
            {
                int availAcro = Math.Max(0, gRight - gLeft - minSb);
                int clampedAcro = Math.Min(effectiveMinAcro, availAcro);
                splitX = gLeft + clampedAcro;
                sbW = Math.Max(minSb, Math.Min(maxSb, gRight - splitX));
                splitX = gRight - sbW;
            }

            acroTarget = new Native.RECT
            {
                Left = gLeft,
                Top = gTop,
                Right = Math.Max(gLeft + 120, splitX),
                Bottom = gBottom
            };
            sbTarget = new Native.RECT
            {
                Left = splitX,
                Top = gTop,
                Right = gRight,
                Bottom = gBottom
            };
        }

        private Native.RECT RestoreDockedAcrobat(IntPtr acroHwnd, bool restoreFocus)
        {
            Native.RECT finalTarget = new Native.RECT();
            if (acroHwnd == IntPtr.Zero) return finalTarget;
            DockState st;
            if (!_dockedStates.TryGetValue(acroHwnd, out st))
            {
                if (Native.IsWindow(acroHwnd)) finalTarget = Native.GetVisualRect(acroHwnd);
                return finalTarget;
            }
            _dockedStates.Remove(acroHwnd);

            if (!Native.IsWindow(acroHwnd) || Native.IsIconic(acroHwnd) || !Native.IsWindowVisible(acroHwnd))
            {
                return finalTarget;
            }

            try
            {
                Native.RECT curWork = Native.GetWorkArea(acroHwnd);
                bool sameMonitor = Native.RectEquals(curWork, st.PreDockWorkArea, 20);
                IntPtr prevFg = Native.GetForegroundWindow();

                // Only run COM lock synchronously if Acrobat is currently in live FitWidth mode (e.g. mid-drag collapse).
                // In normal docked state, zoom is already pre-locked at the exact FitWidth percentage -> 0ms COM wait!
                if (_acrobatZoomIsLiveFitWidth)
                {
                    AcrobatZoomHelper.LockCurrentZoomSync(acroHwnd, 200);
                    _acrobatZoomIsLiveFitWidth = false;
                }

                if (st.WasZoomed)
                {
                    finalTarget = curWork;
                }
                else
                {
                    Native.RECT curVis = Native.GetVisualRect(acroHwnd);
                    if (sameMonitor &&
                        Math.Abs(curVis.Left - st.GroupLeft) <= 60 &&
                        Math.Abs(curVis.Top - st.GroupTop) <= 60)
                    {
                        finalTarget = st.PreDockVisualRect;
                    }
                    else
                    {
                        int desiredW = Math.Min(curWork.Right - curVis.Left, Math.Max(curVis.Width, st.PreDockVisualRect.Width));
                        finalTarget = new Native.RECT
                        {
                            Left = curVis.Left,
                            Top = curVis.Top,
                            Right = curVis.Left + desiredW,
                            Bottom = curVis.Bottom
                        };
                    }
                }

                // Clamp strictly within current monitor work area
                if (finalTarget.Left < curWork.Left) finalTarget.Left = curWork.Left;
                if (finalTarget.Top < curWork.Top) finalTarget.Top = curWork.Top;
                if (finalTarget.Right > curWork.Right) finalTarget.Right = curWork.Right;
                if (finalTarget.Bottom > curWork.Bottom) finalTarget.Bottom = curWork.Bottom;

                // Synchronous SetWindowPos (~34ms) keeps Acrobat expansion and sidebar hiding locked to the exact same frame
                uint flags = restoreFocus
                    ? Native.SWP_SHOWWINDOW
                    : (Native.SWP_NOACTIVATE | Native.SWP_NOZORDER);
                IntPtr zTarget = restoreFocus ? Native.HWND_TOP : IntPtr.Zero;
                SetVisualRectCached(
                    acroHwnd,
                    finalTarget.Left,
                    finalTarget.Top,
                    finalTarget.Width,
                    finalTarget.Height,
                    zTarget,
                    flags
                );
                if (st.WasZoomed && !Native.IsZoomed(acroHwnd))
                {
                    Native.ShowWindow(acroHwnd, Native.SW_MAXIMIZE);
                }
                if (restoreFocus)
                {
                    Native.SetForegroundWindow(acroHwnd);
                }
                else if (prevFg != IntPtr.Zero && prevFg != acroHwnd && prevFg != _sidebarHwnd && Native.IsWindow(prevFg))
                {
                    Native.SetForegroundWindow(prevFg);
                }
                Logger.Info(string.Format("Restored Acrobat hwnd=0x{0:X} wasZoomed={1}", acroHwnd.ToInt64(), st.WasZoomed));
            }
            catch (Exception ex)
            {
                Logger.Error("RestoreDockedAcrobat failed: " + ex.Message);
            }
            return finalTarget;
        }

        private void RestoreAllDockedAcrobatWindows(bool restoreFocus)
        {
            List<IntPtr> keys = new List<IntPtr>(_dockedStates.Keys);
            for (int i = 0; i < keys.Count; i++)
            {
                RestoreDockedAcrobat(keys[i], restoreFocus);
            }
        }

        private void PruneDeadDockStates()
        {
            List<IntPtr> dead = null;
            foreach (KeyValuePair<IntPtr, DockState> kv in _dockedStates)
            {
                if (!Native.IsWindow(kv.Key))
                {
                    if (dead == null) dead = new List<IntPtr>();
                    dead.Add(kv.Key);
                }
            }
            if (dead != null)
            {
                for (int i = 0; i < dead.Count; i++)
                {
                    _dockedStates.Remove(dead[i]);
                    _framePaddingCache.Remove(dead[i]);
                }
            }
        }

        private bool EnsureSidebarLaunched(Native.RECT initialSbVisual, double scale)
        {
            IntPtr existing = FindSidebarWindow();
            if (existing != IntPtr.Zero)
            {
                _isLaunchingSidebar = false;
                return true;
            }
            if (_isLaunchingSidebar && (DateTime.UtcNow - _lastLaunchUtc).TotalSeconds < 6)
            {
                return true;
            }
            string browser = FindBrowserExe();
            if (string.IsNullOrEmpty(browser))
            {
                Logger.Error("Neither msedge.exe nor chrome.exe found.");
                return false;
            }
            try
            {
                Directory.CreateDirectory(_profileDir);
                int wDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, (int)Math.Round(initialSbVisual.Width / Math.Max(1.0, scale)));
                int hDip = Math.Max(480, (int)Math.Round(initialSbVisual.Height / Math.Max(1.0, scale)));
                int xDip = (int)Math.Round(initialSbVisual.Left / Math.Max(1.0, scale));
                int yDip = (int)Math.Round(initialSbVisual.Top / Math.Max(1.0, scale));
                string args = string.Format(
                    "--app=\"{0}\" --user-data-dir=\"{1}\" --window-position={2},{3} --window-size={4},{5} --no-first-run --no-default-browser-check --disable-features=TranslateUI",
                    _sidebarUrl,
                    _profileDir,
                    xDip,
                    yDip,
                    wDip,
                    hDip
                );
                ProcessStartInfo psi = new ProcessStartInfo
                {
                    FileName = browser,
                    Arguments = args,
                    UseShellExecute = false
                };
                _browserProc = Process.Start(psi);
                _isLaunchingSidebar = true;
                _lastLaunchUtc = DateTime.UtcNow;
                _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(900);
                _lastAppliedPosKey = "";
                _lastZPairKey = "";
                Logger.Info("Launched PDF sidebar browser: " + browser);
                return true;
            }
            catch (Exception ex)
            {
                Logger.Error("Launch sidebar failed: " + ex.Message);
                return false;
            }
        }

        private void ShowSidebar()
        {
            CancelMoveSize();
            CancelPendingHideSb();
            IntPtr acro = FindActiveAcrobatWindow();
            if (acro != IntPtr.Zero) _acroHwnd = acro;

            IntPtr existingSb = FindSidebarWindow();
            if (existingSb == IntPtr.Zero && string.IsNullOrEmpty(FindBrowserExe()))
            {
                Logger.Error("Cannot open PDF sidebar: browser executable missing.");
                return;
            }

            bool wasAlreadyExpanded = _sidebarExpanded;
            _sidebarExpanded = true;
            _lastAppliedPosKey = "";
            _lastZPairKey = "";
            _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(wasAlreadyExpanded ? 200 : 350);
            _transitionSettleUntilUtc = DateTime.UtcNow.AddMilliseconds(120);

            Native.RECT initialSbRect = new Native.RECT { Left = 800, Top = 0, Right = 800 + _savedWidthDip, Bottom = 820 };
            Native.RECT acroTarget = new Native.RECT();
            Native.RECT work = new Native.RECT();
            DockState st = null;
            bool hasAcroTargets = false;
            double scale = 1.0;

            if (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd) && !Native.IsIconic(_acroHwnd))
            {
                scale = Native.GetScaleForWindow(_acroHwnd);
                work = Native.GetWorkArea(_acroHwnd);
                int desiredSbPx = (int)Math.Round(_savedWidthDip * scale);
                st = EnsureDockState(_acroHwnd, desiredSbPx);
                if (st != null)
                {
                    ComputeDockedRects(st, work, scale, desiredSbPx, out acroTarget, out initialSbRect);
                    hasAcroTargets = true;
                }
            }

            if (!EnsureSidebarLaunched(initialSbRect, scale))
            {
                _sidebarExpanded = false;
                RestoreDockedAcrobat(_acroHwnd, false);
                UpdatePillVisual();
                return;
            }

            // 1. Place and show sidebar FIRST (~5ms) so the right-hand slot is already painted when Acrobat pulls back (zero desktop flash)
            IntPtr sb = FindSidebarWindow();
            if (sb != IntPtr.Zero)
            {
                if (Native.IsIconic(sb)) Native.ShowWindow(sb, Native.SW_RESTORE);
                if (hasAcroTargets)
                {
                    SetVisualRectCached(
                        sb,
                        initialSbRect.Left,
                        initialSbRect.Top,
                        initialSbRect.Width,
                        initialSbRect.Height,
                        Native.HWND_TOP,
                        Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW
                    );
                    Native.RECT actualSb = Native.GetVisualRect(sb);
                    if (actualSb.Width > initialSbRect.Width + 2)
                    {
                        int maxSb = GetMaxSidebarWidthPx(work, scale);
                        int clampedW = Math.Min(maxSb, actualSb.Width);
                        int newSplitX = Math.Max(work.Left, initialSbRect.Right - clampedW);
                        SetVisualRectCached(
                            sb,
                            newSplitX,
                            initialSbRect.Top,
                            actualSb.Width,
                            initialSbRect.Height,
                            Native.HWND_TOP,
                            Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW
                        );
                        actualSb = Native.GetVisualRect(sb);
                        acroTarget.Right = Math.Max(acroTarget.Left + 120, actualSb.Left);
                    }
                    _lastAppliedSbVisual = actualSb;
                    _hasAppliedSb = true;
                }
                else
                {
                    Native.ShowWindow(sb, Native.SW_SHOWNOACTIVATE);
                }
            }

            // 2. Narrow Acrobat synchronously (~32ms) right behind the sidebar in one atomic beat
            if (hasAcroTargets && st != null && _acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd) && !Native.IsIconic(_acroHwnd))
            {
                if (Native.IsZoomed(_acroHwnd))
                {
                    UnmaximizeWindowToVisualRect(_acroHwnd, acroTarget, scale, false);
                    if (sb != IntPtr.Zero)
                    {
                        Native.SetWindowPos(_acroHwnd, sb, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                    }
                }
                else
                {
                    IntPtr zOrder = (sb != IntPtr.Zero) ? sb : IntPtr.Zero;
                    uint zFlags = (sb != IntPtr.Zero) ? Native.SWP_NOACTIVATE : (Native.SWP_NOACTIVATE | Native.SWP_NOZORDER);
                    SetVisualRectCached(
                        _acroHwnd,
                        acroTarget.Left,
                        acroTarget.Top,
                        acroTarget.Width,
                        acroTarget.Height,
                        zOrder,
                        zFlags
                    );
                }
                st.LastAppliedAcroVisual = Native.GetVisualRect(_acroHwnd);
                st.HasAppliedAcro = true;
            }

            if (sb != IntPtr.Zero)
            {
                Native.SetForegroundWindow(sb);
            }

            UpdatePillVisual();
            if (hasAcroTargets)
            {
                _standaloneMode = false;
                int seamX = (_hasAppliedSb && sb != IntPtr.Zero) ? _lastAppliedSbVisual.Left : acroTarget.Right;
                UpdatePillPositionOnly(seamX, acroTarget.Top, acroTarget.Bottom, work, scale, true, IntPtr.Zero);
                _pillLockUntilUtc = DateTime.UtcNow.AddMilliseconds(120);
            }
            else
            {
                _standaloneMode = true;
                HidePill();
                Logger.Info("Opened PDF sidebar in standalone/pinned mode (no active Acrobat window).");
            }

            if (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd) && !Native.IsIconic(_acroHwnd))
            {
                // Since Acrobat already finished resizing synchronously above, delayMs=0; fast-path skips ZoomTo completely if scale already matches!
                TriggerFitWidthForAcrobat(_acroHwnd, true, true, 0);
            }

            if (existingSb != IntPtr.Zero)
            {
                string curTitle = (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd))
                    ? (Native.GetWindowTextStr(_acroHwnd) ?? "")
                    : "";
                if (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd) && !Native.IsIconic(_acroHwnd))
                {
                    _hadObservedAcro = true;
                    _lastObservedAcroHwnd = _acroHwnd;
                    _lastObservedAcroTitle = curTitle;
                }
                SchedulePdfContextHint("sidebar_shown", curTitle, true);
            }
        }

        private void HideSidebar()
        {
            CancelMoveSize();
            CancelPendingHideSb();
            _sidebarExpanded = false;
            _standaloneMode = false;
            _hasAppliedSb = false;
            _lastFitWidthTitle = "";
            _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(250);
            _transitionSettleUntilUtc = DateTime.UtcNow.AddMilliseconds(120);
            IntPtr sb = FindSidebarWindow();
            if (sb != IntPtr.Zero && _lastTopmostState)
            {
                Native.SetWindowPos(sb, Native.HWND_NOTOPMOST, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
            }
            _lastTopmostState = false;
            _lastAppliedPosKey = "";
            _lastZPairKey = "";

            // 1. Expand Acrobat synchronously (~34ms) ON TOP of the sidebar (0ms COM wait when pre-locked, 0 desktop flash)
            Native.RECT restoredRect = RestoreDockedAcrobat(_acroHwnd, true);
            // 2. Hide sidebar silently behind the already-expanded Acrobat window (~2ms)
            if (sb != IntPtr.Zero && Native.IsWindowVisible(sb))
            {
                SuppressDwmTransitionsBriefly(IntPtr.Zero, sb);
                Native.ShowWindow(sb, Native.SW_HIDE);
            }
            UpdatePillVisual();
            if (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd) && !Native.IsIconic(_acroHwnd))
            {
                double scale = Native.GetScaleForWindow(_acroHwnd);
                Native.RECT work = Native.GetWorkArea(_acroHwnd);
                Native.RECT pillRef = (restoredRect.Width > 0 && restoredRect.Height > 0) ? restoredRect : work;
                int topPx = Math.Max(work.Top, pillRef.Top);
                int bottomPx = Math.Min(work.Bottom, pillRef.Bottom);
                UpdatePillPositionOnly(Math.Min(work.Right, pillRef.Right), topPx, bottomPx, work, scale, true, IntPtr.Zero);
                _pillLockUntilUtc = DateTime.UtcNow.AddMilliseconds(120);
            }
        }

        private void ToggleSidebar()
        {
            if (_sidebarExpanded) HideSidebar();
            else ShowSidebar();
        }

        private void RefreshSidebar()
        {
            IntPtr sb = FindSidebarWindow();
            if (sb == IntPtr.Zero)
            {
                ShowSidebar();
                return;
            }
            if (!Native.IsWindowVisible(sb))
            {
                ShowSidebar();
            }
            Native.SetForegroundWindow(sb);
            DispatcherTimer t = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(60) };
            t.Tick += delegate
            {
                t.Stop();
                if (Native.GetForegroundWindow() == sb)
                {
                    Native.SendCtrlShiftR();
                }
            };
            t.Start();
        }

        private static Viewbox CreateSparkleIcon(double sizeDip, Brush fill)
        {
            Viewbox vb = new Viewbox
            {
                Width = sizeDip,
                Height = sizeDip,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center
            };
            Canvas canvas = new Canvas { Width = 24, Height = 24 };
            System.Windows.Shapes.Path p = new System.Windows.Shapes.Path
            {
                Data = Geometry.Parse("M12 1.5C12.9 7.4 16.6 11.1 22.5 12C16.6 12.9 12.9 16.6 12 22.5C11.1 16.6 7.4 12.9 1.5 12C7.4 11.1 11.1 7.4 12 1.5Z"),
                Fill = fill
            };
            canvas.Children.Add(p);
            vb.Child = canvas;
            return vb;
        }

        private static Viewbox CreateCollapseIcon(double sizeDip, Brush stroke)
        {
            Viewbox vb = new Viewbox
            {
                Width = sizeDip,
                Height = sizeDip,
                HorizontalAlignment = HorizontalAlignment.Center,
                VerticalAlignment = VerticalAlignment.Center
            };
            Canvas canvas = new Canvas { Width = 24, Height = 24 };
            System.Windows.Shapes.Path frame = new System.Windows.Shapes.Path
            {
                Data = Geometry.Parse("M5 4 H19 A2 2 0 0 1 21 6 V18 A2 2 0 0 1 19 20 H5 A2 2 0 0 1 3 18 V6 A2 2 0 0 1 5 4 Z M15 4 V20"),
                Stroke = stroke,
                StrokeThickness = 2.0,
                StrokeLineJoin = PenLineJoin.Round,
                StrokeStartLineCap = PenLineCap.Round,
                StrokeEndLineCap = PenLineCap.Round,
                Fill = Brushes.Transparent
            };
            System.Windows.Shapes.Path chevron = new System.Windows.Shapes.Path
            {
                Data = Geometry.Parse("M8 9 L11 12 L8 15"),
                Stroke = stroke,
                StrokeThickness = 2.0,
                StrokeLineJoin = PenLineJoin.Round,
                StrokeStartLineCap = PenLineCap.Round,
                StrokeEndLineCap = PenLineCap.Round,
                Fill = Brushes.Transparent
            };
            canvas.Children.Add(frame);
            canvas.Children.Add(chevron);
            vb.Child = canvas;
            return vb;
        }

        private void ApplyPillAppearance()
        {
            if (_sidebarExpanded)
            {
                _pillBorder.Child = _collapseIcon;
                _pillBorder.Background = _pillHovered ? _expandedHoverBg : _expandedBg;
                _pillBorder.BorderBrush = _expandedBorder;
                _pillBorder.Opacity = _pillHovered ? 1.0 : 0.96;
            }
            else
            {
                _pillBorder.Child = _sparkleIcon;
                _pillBorder.Background = _collapsedBg;
                _pillBorder.BorderBrush = _collapsedBorder;
                _pillBorder.Opacity = _pillHovered ? 1.0 : 0.92;
            }
        }

        private void UpdatePillVisual()
        {
            ApplyPillAppearance();
            _pillBorder.ToolTip = _sidebarExpanded
                ? "点击收起 PDF 助手并还原文档宽度（快捷键 Ctrl+Alt+G）"
                : "Gemini PDF 助手（点击并排展开，快捷键 Ctrl+Alt+G）";
        }

        private void BeginMoveSize(IntPtr hwnd, MoveSizeKind kind)
        {
            if (hwnd == IntPtr.Zero || kind == MoveSizeKind.None) return;
            if (_moveSizeHwnd == hwnd && _moveSizeKind == kind) return;
            _moveSizeHwnd = hwnd;
            _moveSizeKind = kind;
            _moveSizeStartUtc = DateTime.UtcNow;
            IntPtr sb = FindSidebarWindow();
            _dragStartSbRect = (sb != IntPtr.Zero && Native.IsWindow(sb)) ? Native.GetVisualRect(sb) : new Native.RECT();
            _dragStartAcroRect = (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd)) ? Native.GetVisualRect(_acroHwnd) : new Native.RECT();
            _lastDragSeenRect = (kind == MoveSizeKind.Sidebar) ? _dragStartSbRect : _dragStartAcroRect;
            _dragDidResize = false;
            if (!_dragSyncTimer.IsEnabled) _dragSyncTimer.Start();
            if (_sidebarExpanded && _acroHwnd != IntPtr.Zero)
            {
                // Engage live FitWidth during active border drag so PDF rescales smoothly at 60fps
                TriggerFitWidthForAcrobat(_acroHwnd, false, false, 0);
            }
        }

        private void CancelMoveSize()
        {
            _moveSizeHwnd = IntPtr.Zero;
            _moveSizeKind = MoveSizeKind.None;
            _dragDidResize = false;
            if (_dragSyncTimer.IsEnabled) _dragSyncTimer.Stop();
        }

        private void HandleMoveSizeStart(IntPtr hwnd)
        {
            if (_shuttingDown || hwnd == IntPtr.Zero) return;
            IntPtr sb = FindSidebarWindow();
            if (_sidebarExpanded && sb != IntPtr.Zero && hwnd == sb)
            {
                BeginMoveSize(sb, MoveSizeKind.Sidebar);
            }
            else if (_acroHwnd != IntPtr.Zero && hwnd == _acroHwnd)
            {
                BeginMoveSize(_acroHwnd, MoveSizeKind.Acrobat);
            }
        }

        private void HandleMoveSizeEnd(IntPtr hwnd)
        {
            if (_shuttingDown) return;
            if (_moveSizeHwnd != IntPtr.Zero && (hwnd == IntPtr.Zero || hwnd == _moveSizeHwnd))
            {
                FinishMoveSize();
            }
        }

        private void OnDragSyncTick(object sender, EventArgs e)
        {
            if (_shuttingDown || _moveSizeHwnd == IntPtr.Zero)
            {
                CancelMoveSize();
                return;
            }
            if (!Native.IsWindow(_moveSizeHwnd))
            {
                FinishMoveSize();
                return;
            }

            // Safety exit in case EVENT_SYSTEM_MOVESIZEEND was dropped
            if ((DateTime.UtcNow - _moveSizeStartUtc).TotalMilliseconds > 250 &&
                !Native.IsInMoveSize(_moveSizeHwnd) &&
                (Native.GetAsyncKeyState(Native.VK_LBUTTON) & 0x8000) == 0)
            {
                FinishMoveSize();
                return;
            }

            if (_acroHwnd == IntPtr.Zero || !Native.IsWindow(_acroHwnd) || Native.IsIconic(_acroHwnd))
            {
                return;
            }

            Native.RECT work = Native.GetWorkArea(_acroHwnd);
            double scale = Native.GetScaleForWindow(_acroHwnd);
            int minSb = GetMinSidebarWidthPx(scale);
            int maxSb = GetMaxSidebarWidthPx(work, scale);
            int minAcro = GetMinAcrobatWidthPx(scale);
            int minH = (int)Math.Round(360 * scale);

            if (_moveSizeKind == MoveSizeKind.Sidebar && _sidebarExpanded)
            {
                IntPtr sb = _moveSizeHwnd;
                Native.RECT curSb = Native.GetVisualRect(sb);
                if (Native.RectEquals(curSb, _lastDragSeenRect, 0)) return;
                _lastDragSeenRect = curSb;

                bool sizeChanged = Math.Abs(curSb.Width - _dragStartSbRect.Width) >= 1 ||
                                   Math.Abs(curSb.Height - _dragStartSbRect.Height) >= 1;
                if (sizeChanged) _dragDidResize = true;
                if (!_dragDidResize) return;

                int acroTop = Math.Max(work.Top, curSb.Top);
                int acroBottom = Math.Min(work.Bottom, Math.Max(acroTop + minH, curSb.Bottom));
                int acroLeft = _dragStartAcroRect.Left;
                int acroRight = curSb.Left;

                if (acroRight - acroLeft < minAcro)
                {
                    acroLeft = Math.Max(work.Left, acroRight - minAcro);
                    if (acroRight - acroLeft < minAcro)
                    {
                        acroRight = acroLeft + minAcro;
                    }
                }

                if (acroRight > acroLeft + 120)
                {
                    Native.RECT curAcro = Native.GetVisualRect(_acroHwnd);
                    Native.RECT desiredAcro = new Native.RECT
                    {
                        Left = acroLeft,
                        Top = acroTop,
                        Right = acroRight,
                        Bottom = acroBottom
                    };
                    if (!Native.RectEquals(curAcro, desiredAcro, 0))
                    {
                        SetVisualRectCached(
                            _acroHwnd,
                            acroLeft,
                            acroTop,
                            acroRight - acroLeft,
                            acroBottom - acroTop,
                            IntPtr.Zero,
                            Native.SWP_NOACTIVATE | Native.SWP_NOZORDER | Native.SWP_ASYNCWINDOWPOS
                        );
                        DockState st;
                        if (_dockedStates.TryGetValue(_acroHwnd, out st))
                        {
                            st.LastAppliedAcroVisual = Native.GetVisualRect(_acroHwnd);
                            st.HasAppliedAcro = true;
                        }
                    }
                }

                UpdatePillPositionOnly(curSb.Left, acroTop, acroBottom, work, scale, true, IntPtr.Zero);
            }
            else if (_moveSizeKind == MoveSizeKind.Acrobat)
            {
                Native.RECT curAcro = Native.GetVisualRect(_acroHwnd);
                if (Native.RectEquals(curAcro, _lastDragSeenRect, 0)) return;
                _lastDragSeenRect = curAcro;

                IntPtr sb = FindSidebarWindow();
                if (_sidebarExpanded && sb != IntPtr.Zero && Native.IsWindowVisible(sb) && !Native.IsIconic(sb))
                {
                    bool rightEdgeResize = Math.Abs(curAcro.Left - _dragStartAcroRect.Left) <= 4 &&
                                           Math.Abs(curAcro.Right - _dragStartAcroRect.Right) >= 2;
                    int sbTop = Math.Max(work.Top, curAcro.Top);
                    int sbBottom = Math.Min(work.Bottom, Math.Max(sbTop + minH, curAcro.Bottom));
                    int sbLeft;
                    int sbW;
                    if (rightEdgeResize)
                    {
                        int anchorRight = Math.Min(work.Right, _dragStartSbRect.Right);
                        sbW = Math.Max(minSb, Math.Min(maxSb, anchorRight - curAcro.Right));
                        sbLeft = anchorRight - sbW;
                    }
                    else
                    {
                        sbW = Math.Max(minSb, Math.Min(maxSb, (int)Math.Round(_savedWidthDip * scale)));
                        sbLeft = Math.Min(work.Right - sbW, curAcro.Right);
                        sbLeft = Math.Max(work.Left, sbLeft);
                    }

                    SetVisualRectCached(
                        sb,
                        sbLeft,
                        sbTop,
                        sbW,
                        sbBottom - sbTop,
                        IntPtr.Zero,
                        Native.SWP_NOACTIVATE | Native.SWP_NOZORDER | Native.SWP_ASYNCWINDOWPOS
                    );
                    _lastAppliedSbVisual = Native.GetVisualRect(sb);
                    _hasAppliedSb = true;
                    UpdatePillPositionOnly(sbLeft, sbTop, sbBottom, work, scale, true, IntPtr.Zero);
                }
                else
                {
                    int pillTop = Math.Max(work.Top, curAcro.Top);
                    int pillBottom = Math.Min(work.Bottom, curAcro.Bottom);
                    UpdatePillPositionOnly(Math.Min(work.Right, curAcro.Right), pillTop, pillBottom, work, scale, true, IntPtr.Zero);
                }
            }
        }

        private void FinishMoveSize()
        {
            MoveSizeKind kind = _moveSizeKind;
            IntPtr movedHwnd = _moveSizeHwnd;
            CancelMoveSize();

            if (_acroHwnd == IntPtr.Zero || !Native.IsWindow(_acroHwnd) || Native.IsIconic(_acroHwnd))
            {
                return;
            }

            Native.RECT work = Native.GetWorkArea(_acroHwnd);
            double scale = Native.GetScaleForWindow(_acroHwnd);
            int minSb = GetMinSidebarWidthPx(scale);
            int maxSb = GetMaxSidebarWidthPx(work, scale);
            int minAcro = GetMinAcrobatWidthPx(scale);

            DockState st;
            _dockedStates.TryGetValue(_acroHwnd, out st);

            if (kind == MoveSizeKind.Sidebar && _sidebarExpanded && movedHwnd != IntPtr.Zero && Native.IsWindow(movedHwnd))
            {
                Native.RECT curSb = Native.GetVisualRect(movedHwnd);
                bool widthChanged = Math.Abs(curSb.Width - _dragStartSbRect.Width) >= 2;
                bool heightChanged = Math.Abs(curSb.Height - _dragStartSbRect.Height) >= 2;

                if (widthChanged)
                {
                    int clampedSbW = Math.Max(minSb, Math.Min(maxSb, curSb.Width));
                    _savedWidthDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, Math.Min(MAX_SIDEBAR_WIDTH_DIP_CAP, (int)Math.Round(clampedSbW / scale)));
                    SavePrefs();
                    if (st != null)
                    {
                        if (Math.Abs(curSb.Right - _dragStartSbRect.Right) > 4)
                        {
                            st.GroupRight = Math.Min(work.Right, Math.Max(work.Left + minAcro + minSb, curSb.Right));
                        }
                        if (curSb.Left < st.GroupLeft + minAcro)
                        {
                            st.GroupLeft = Math.Max(work.Left, Math.Min(st.GroupLeft, curSb.Left - minAcro));
                        }
                    }
                    Logger.Info(string.Format("Sidebar resized by user: widthDip={0} (px={1})", _savedWidthDip, clampedSbW));
                }

                if ((widthChanged || heightChanged) && st != null)
                {
                    st.GroupTop = Math.Max(work.Top, curSb.Top);
                    st.GroupBottom = Math.Min(work.Bottom, curSb.Bottom);
                }
            }
            else if (kind == MoveSizeKind.Acrobat && _sidebarExpanded)
            {
                Native.RECT curAcro = Native.GetVisualRect(_acroHwnd);
                if (st != null)
                {
                    if (Native.IsZoomed(_acroHwnd))
                    {
                        st.GroupLeft = work.Left;
                        st.GroupTop = work.Top;
                        st.GroupRight = work.Right;
                        st.GroupBottom = work.Bottom;
                    }
                    else
                    {
                        bool rightEdgeResize = Math.Abs(curAcro.Left - _dragStartAcroRect.Left) <= 4 &&
                                               Math.Abs(curAcro.Right - _dragStartAcroRect.Right) >= 2;
                        bool manuallyMovedOrSized =
                            Math.Abs(curAcro.Left - _dragStartAcroRect.Left) > 4 ||
                            Math.Abs(curAcro.Top - _dragStartAcroRect.Top) > 4 ||
                            Math.Abs(curAcro.Height - _dragStartAcroRect.Height) > 4;
                        if (manuallyMovedOrSized)
                        {
                            st.WasZoomed = false;
                        }
                        st.GroupLeft = Math.Max(work.Left, curAcro.Left);
                        st.GroupTop = Math.Max(work.Top, curAcro.Top);
                        st.GroupBottom = Math.Min(work.Bottom, curAcro.Bottom);
                        if (rightEdgeResize)
                        {
                            int anchorRight = Math.Min(work.Right, _dragStartSbRect.Right);
                            int newSbW = Math.Max(minSb, Math.Min(maxSb, anchorRight - curAcro.Right));
                            _savedWidthDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, Math.Min(MAX_SIDEBAR_WIDTH_DIP_CAP, (int)Math.Round(newSbW / scale)));
                            st.GroupRight = anchorRight;
                            SavePrefs();
                            Logger.Info(string.Format("Acrobat right edge resized by user: sidebar widthDip={0} (px={1})", _savedWidthDip, newSbW));
                        }
                        else
                        {
                            int curSbW = Math.Max(minSb, Math.Min(maxSb, (int)Math.Round(_savedWidthDip * scale)));
                            st.GroupRight = Math.Min(work.Right, curAcro.Right + curSbW);
                        }
                    }
                }
            }

            _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(250);
            _lastAppliedPosKey = "";
            PositionWindows(true);
            if (_sidebarExpanded && _acroHwnd != IntPtr.Zero)
            {
                // After drag settles, confirm FitWidth and pre-lock so subsequent collapse is 0ms
                TriggerFitWidthForAcrobat(_acroHwnd, false, true, 120);
            }
        }

        private void UpdatePillPositionOnly(int anchorRightPx, int topPx, int bottomPx, Native.RECT work, double scale, bool contextActive, IntPtr zAboveAcro)
        {
            int handleWPx = (int)Math.Round(HANDLE_WIDTH_DIP * scale);
            int handleHPx = (int)Math.Round(HANDLE_HEIGHT_DIP * scale);
            int railCenterOffsetPx = (int)Math.Round(HANDLE_RAIL_CENTER_OFFSET_DIP * scale);
            int handleLeft = Math.Max(work.Left, Math.Min(work.Right - handleWPx, anchorRightPx - railCenterOffsetPx - (handleWPx / 2)));
            int bottomMarginPx = (int)Math.Round(96 * scale);
            int minTopPx = topPx + (int)Math.Round(80 * scale);
            int maxTopPx = bottomPx - handleHPx - (int)Math.Round(56 * scale);
            if (maxTopPx < minTopPx) maxTopPx = minTopPx;
            int desiredTopPx = bottomPx - handleHPx - bottomMarginPx;
            int handleTop = Math.Max(minTopPx, Math.Min(maxTopPx, desiredTopPx));

            if (contextActive)
            {
                ShowPillAt(Native.HWND_TOPMOST, handleLeft, handleTop, handleWPx, handleHPx, scale);
                _pillTopmostState = true;
            }
            else
            {
                if (_pillTopmostState && _selfHwnd != IntPtr.Zero)
                {
                    Native.SetWindowPos(_selfHwnd, Native.HWND_NOTOPMOST, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                    _pillTopmostState = false;
                }
                IntPtr pillZ = zAboveAcro != IntPtr.Zero ? zAboveAcro : Native.HWND_TOP;
                ShowPillAt(pillZ, handleLeft, handleTop, handleWPx, handleHPx, scale);
            }
        }

        private static bool IsProcessNameOneOf(IntPtr hwnd, string[] names)
        {
            if (hwnd == IntPtr.Zero) return false;
            uint pid;
            Native.GetWindowThreadProcessId(hwnd, out pid);
            if (pid == 0) return false;
            try
            {
                using (Process p = Process.GetProcessById((int)pid))
                {
                    string pn = (p.ProcessName ?? "").ToUpperInvariant();
                    for (int i = 0; i < names.Length; i++)
                    {
                        if (pn == names[i]) return true;
                    }
                }
            }
            catch { }
            return false;
        }

        private List<IntPtr> FindAllSidebarWindows()
        {
            List<IntPtr> result = new List<IntPtr>();
            if (_sidebarHwnd != IntPtr.Zero && Native.IsWindow(_sidebarHwnd))
            {
                string t = Native.GetWindowTextStr(_sidebarHwnd);
                if (!string.IsNullOrEmpty(t) &&
                    (t.IndexOf(SIDEBAR_TITLE_KEY, StringComparison.OrdinalIgnoreCase) >= 0 ||
                     t.IndexOf("Gemini Office", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    result.Add(_sidebarHwnd);
                }
            }
            Native.EnumWindows(delegate(IntPtr h, IntPtr lp)
            {
                if (h == _selfHwnd || result.Contains(h)) return true;
                if (!Native.IsWindow(h)) return true;
                string cls = Native.GetClassNameStr(h);
                if (!string.Equals(cls, "Chrome_WidgetWin_1", StringComparison.OrdinalIgnoreCase)) return true;
                string title = Native.GetWindowTextStr(h);
                if (!string.IsNullOrEmpty(title) &&
                    title.IndexOf(SIDEBAR_TITLE_KEY, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    result.Add(h);
                }
                return true;
            }, IntPtr.Zero);
            return result;
        }

        private IntPtr FindZOrderAboveAcrobat(IntPtr acroHwnd, IntPtr skip1, IntPtr skip2)
        {
            IntPtr cur = acroHwnd;
            for (int i = 0; i < 64 && cur != IntPtr.Zero; i++)
            {
                cur = Native.GetWindow(cur, Native.GW_HWNDPREV);
                if (cur == IntPtr.Zero) break;
                if (cur == skip1 || cur == skip2) continue;
                if (!Native.IsWindowVisible(cur) || Native.IsCloaked(cur)) continue;
                return cur;
            }
            return IntPtr.Zero;
        }

        private void HideSidebarForAcrobatHidden(string reason)
        {
            CancelMoveSize();
            HidePill();
            _pillTopmostState = false;
            List<IntPtr> sidebars = FindAllSidebarWindows();
            int hiddenCount = 0;
            for (int i = 0; i < sidebars.Count; i++)
            {
                IntPtr h = sidebars[i];
                if (Native.IsWindowVisible(h) || !Native.IsIconic(h))
                {
                    Native.SetWindowPos(
                        h,
                        Native.HWND_NOTOPMOST,
                        0, 0, 0, 0,
                        Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE | Native.SWP_HIDEWINDOW
                    );
                    Native.ShowWindowAsync(h, Native.SW_HIDE);
                    hiddenCount++;
                }
            }
            _lastTopmostState = false;
            _lastAppliedPosKey = "";
            _lastZPairKey = "";
            if (!_wasAcrobatHidden)
            {
                _wasAcrobatHidden = true;
                Logger.Info(string.Format("Acrobat hidden ({0}); hid pill and {1} sidebar window(s)", reason, hiddenCount));
            }
        }

        private void PositionWindows(bool force)
        {
            if (_acroHwnd == IntPtr.Zero || !Native.IsWindow(_acroHwnd) || Native.IsIconic(_acroHwnd) || !Native.IsWindowVisible(_acroHwnd))
            {
                return;
            }

            IntPtr sb = FindSidebarWindow();

            // Guard against fighting an active user move/resize loop
            if (_sidebarExpanded && sb != IntPtr.Zero && Native.IsInMoveSize(sb))
            {
                BeginMoveSize(sb, MoveSizeKind.Sidebar);
                return;
            }
            if (Native.IsInMoveSize(_acroHwnd))
            {
                BeginMoveSize(_acroHwnd, MoveSizeKind.Acrobat);
                return;
            }

            double scale = Native.GetScaleForWindow(_acroHwnd);
            Native.RECT work = Native.GetWorkArea(_acroHwnd);
            IntPtr fg = Native.GetForegroundWindow();
            bool fgChanged = (fg != _lastForegroundHwnd);
            _lastForegroundHwnd = fg;

            bool contextActive = (fg == _acroHwnd) ||
                                 (sb != IntPtr.Zero && fg == sb) ||
                                 (fg == _selfHwnd) ||
                                 IsProcessNameOneOf(fg, new string[] { "GEMINIOFFICEBUBBLE" });

            IntPtr zAboveAcro = IntPtr.Zero;
            if (!contextActive)
            {
                zAboveAcro = FindZOrderAboveAcrobat(_acroHwnd, _selfHwnd, sb);
            }

            if (!_sidebarExpanded)
            {
                if (!force && DateTime.UtcNow < _pillLockUntilUtc) return;
                Native.RECT acroRect = Native.GetVisualRect(_acroHwnd);
                int topPx = Math.Max(work.Top, acroRect.Top);
                int bottomPx = Math.Min(work.Bottom, acroRect.Bottom);
                UpdatePillPositionOnly(Math.Min(work.Right, acroRect.Right), topPx, bottomPx, work, scale, contextActive, zAboveAcro);
                return;
            }

            // Let in-flight async ShowSidebar/HideSidebar transitions settle before issuing follow-up SetWindowPos
            if (!force && DateTime.UtcNow < _transitionSettleUntilUtc)
            {
                return;
            }

            // Expanded: keep Acrobat and PDF sidebar docked side-by-side
            int minSb = GetMinSidebarWidthPx(scale);
            int maxSb = GetMaxSidebarWidthPx(work, scale);
            int minAcro = GetMinAcrobatWidthPx(scale);
            int desiredSbPx = Math.Max(minSb, Math.Min(maxSb, (int)Math.Round(_savedWidthDip * scale)));

            DockState st = EnsureDockState(_acroHwnd, desiredSbPx);
            if (st == null) return;

            bool canDetectExternal = (DateTime.UtcNow >= _suppressExternalDetectUntilUtc);

            // Detect external/programmatic width change of the sidebar window
            if (canDetectExternal && sb != IntPtr.Zero && Native.IsWindowVisible(sb) && !Native.IsIconic(sb))
            {
                if (Native.IsZoomed(sb))
                {
                    Native.ShowWindow(sb, Native.SW_RESTORE);
                    force = true;
                }
                else if (_hasAppliedSb)
                {
                    Native.RECT curSb = Native.GetVisualRect(sb);
                    if (Math.Abs(curSb.Width - _lastAppliedSbVisual.Width) >= 4)
                    {
                        int newSbW = Math.Max(minSb, Math.Min(maxSb, curSb.Width));
                        _savedWidthDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, Math.Min(MAX_SIDEBAR_WIDTH_DIP_CAP, (int)Math.Round(newSbW / scale)));
                        desiredSbPx = newSbW;
                        if (Math.Abs(curSb.Right - _lastAppliedSbVisual.Right) > 4 && Math.Abs(curSb.Left - _lastAppliedSbVisual.Left) <= 4)
                        {
                            st.GroupRight = Math.Min(work.Right, Math.Max(work.Left + minAcro + minSb, curSb.Right));
                        }
                        SavePrefs();
                        force = true;
                        TriggerFitWidthForAcrobat(_acroHwnd, false, true, 90);
                    }
                }
            }

            // If user switched to another PDF tab while docked, auto-fit its width too
            string activeAcroTitle = Native.GetWindowTextStr(_acroHwnd);
            if (!string.IsNullOrEmpty(activeAcroTitle) &&
                !string.Equals(activeAcroTitle, _lastFitWidthTitle, StringComparison.Ordinal))
            {
                _lastFitWidthTitle = activeAcroTitle;
                TriggerFitWidthForAcrobat(_acroHwnd, false, true, 120);
            }

            // Detect external move/resize/maximize of Acrobat
            if (canDetectExternal && st.HasAppliedAcro)
            {
                if (Native.IsZoomed(_acroHwnd))
                {
                    st.GroupLeft = work.Left;
                    st.GroupTop = work.Top;
                    st.GroupRight = work.Right;
                    st.GroupBottom = work.Bottom;
                    force = true;
                }
                else
                {
                    Native.RECT curAcro = Native.GetVisualRect(_acroHwnd);
                    if (!Native.RectEquals(curAcro, st.LastAppliedAcroVisual, 4))
                    {
                        bool rightEdgeOnly = Math.Abs(curAcro.Left - st.LastAppliedAcroVisual.Left) <= 4 &&
                                             Math.Abs(curAcro.Top - st.LastAppliedAcroVisual.Top) <= 4 &&
                                             Math.Abs(curAcro.Bottom - st.LastAppliedAcroVisual.Bottom) <= 4 &&
                                             Math.Abs(curAcro.Right - st.LastAppliedAcroVisual.Right) >= 4;
                        if (rightEdgeOnly)
                        {
                            int newSbW = Math.Max(minSb, Math.Min(maxSb, st.GroupRight - curAcro.Right));
                            _savedWidthDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, Math.Min(MAX_SIDEBAR_WIDTH_DIP_CAP, (int)Math.Round(newSbW / scale)));
                            desiredSbPx = newSbW;
                            SavePrefs();
                        }
                        else
                        {
                            st.GroupLeft = Math.Max(work.Left, curAcro.Left);
                            st.GroupTop = Math.Max(work.Top, curAcro.Top);
                            st.GroupBottom = Math.Min(work.Bottom, curAcro.Bottom);
                            st.GroupRight = Math.Min(work.Right, curAcro.Right + desiredSbPx);
                        }
                        force = true;
                    }
                }
            }

            Native.RECT acroTarget;
            Native.RECT sbTarget;
            ComputeDockedRects(st, work, scale, desiredSbPx, out acroTarget, out sbTarget);

            // 1. Position sidebar first (if present) so we immediately catch any Chromium minimum-width clamp
            Native.RECT actualSb = sbTarget;
            if (sb != IntPtr.Zero)
            {
                ApplyCustomIconToSidebar(sb);
                if (!Native.IsWindowVisible(sb))
                {
                    Native.ShowWindowAsync(sb, Native.SW_SHOWNOACTIVATE);
                    force = true;
                }
                if (Native.IsZoomed(sb))
                {
                    Native.ShowWindow(sb, Native.SW_RESTORE);
                    force = true;
                }

                Native.RECT curSb = Native.GetVisualRect(sb);
                if (force || !Native.RectEquals(curSb, sbTarget, 2))
                {
                    SetVisualRectCached(
                        sb,
                        sbTarget.Left,
                        sbTarget.Top,
                        sbTarget.Width,
                        sbTarget.Height,
                        IntPtr.Zero,
                        Native.SWP_NOACTIVATE | Native.SWP_NOZORDER | Native.SWP_SHOWWINDOW
                    );
                    actualSb = Native.GetVisualRect(sb);
                    // Handle Chromium enforcing a larger minimum width than requested
                    if (actualSb.Width > sbTarget.Width + 2)
                    {
                        int clampedW = Math.Min(maxSb, actualSb.Width);
                        int newSplitX = Math.Max(work.Left, sbTarget.Right - clampedW);
                        SetVisualRectCached(
                            sb,
                            newSplitX,
                            sbTarget.Top,
                            actualSb.Width,
                            sbTarget.Height,
                            IntPtr.Zero,
                            Native.SWP_NOACTIVATE | Native.SWP_NOZORDER | Native.SWP_SHOWWINDOW
                        );
                        actualSb = Native.GetVisualRect(sb);
                        sbTarget = actualSb;
                        acroTarget.Right = Math.Max(acroTarget.Left + 120, actualSb.Left);
                        int actualDip = Math.Max(MIN_SIDEBAR_WIDTH_DIP, Math.Min(MAX_SIDEBAR_WIDTH_DIP_CAP, (int)Math.Round(actualSb.Width / scale)));
                        if (actualDip != _savedWidthDip)
                        {
                            _savedWidthDip = actualDip;
                            SavePrefs();
                        }
                    }
                    else if (!Native.RectEquals(actualSb, sbTarget, 2))
                    {
                        // One immediate refinement pass if frame padding just became valid after unhide
                        SetVisualRectCached(
                            sb,
                            sbTarget.Left,
                            sbTarget.Top,
                            sbTarget.Width,
                            sbTarget.Height,
                            IntPtr.Zero,
                            Native.SWP_NOACTIVATE | Native.SWP_NOZORDER | Native.SWP_SHOWWINDOW
                        );
                        actualSb = Native.GetVisualRect(sb);
                    }
                }
                else
                {
                    actualSb = curSb;
                }
                _lastAppliedSbVisual = actualSb;
                _hasAppliedSb = true;
            }

            // 2. Position Acrobat flush to the left of the sidebar
            if (Native.IsZoomed(_acroHwnd))
            {
                UnmaximizeWindowToVisualRect(_acroHwnd, acroTarget, scale, false);
            }
            else
            {
                Native.RECT curAcro = Native.GetVisualRect(_acroHwnd);
                if (force || !Native.RectEquals(curAcro, acroTarget, 2))
                {
                    SetVisualRectCached(
                        _acroHwnd,
                        acroTarget.Left,
                        acroTarget.Top,
                        acroTarget.Width,
                        acroTarget.Height,
                        IntPtr.Zero,
                        Native.SWP_NOACTIVATE | Native.SWP_NOZORDER
                    );
                }
            }
            Native.RECT actualAcro = Native.GetVisualRect(_acroHwnd);
            // If Acrobat enforced a larger minimum width than requested, shift/adjust sidebar if space permits
            if (sb != IntPtr.Zero && actualAcro.Right > actualSb.Left + 2 && actualAcro.Right + minSb <= work.Right)
            {
                int adjustedSbW = Math.Max(minSb, Math.Min(maxSb, work.Right - actualAcro.Right));
                SetVisualRectCached(
                    sb,
                    actualAcro.Right,
                    sbTarget.Top,
                    adjustedSbW,
                    sbTarget.Height,
                    IntPtr.Zero,
                    Native.SWP_NOACTIVATE | Native.SWP_NOZORDER | Native.SWP_SHOWWINDOW
                );
                actualSb = Native.GetVisualRect(sb);
                _lastAppliedSbVisual = actualSb;
                _hasAppliedSb = true;
            }
            st.LastAppliedAcroVisual = actualAcro;
            st.HasAppliedAcro = true;

            // 3. Synchronize Z-order cleanly:
            // When docked side-by-side without overlap, keep Acrobat and sidebar paired in normal Z-order
            // (no TOPMOST occlusion of Acrobat scrollbars/dialogs or other apps).
            // Fall back to TOPMOST only if an ultra-narrow screen forces overlap.
            if (sb != IntPtr.Zero)
            {
                bool isOverlapping = (actualSb.Left < actualAcro.Right - 4);
                string fgRole = (fg == _acroHwnd) ? "acro" : ((fg == sb) ? "sb" : (contextActive ? "ctx" : "other"));
                string zKey = string.Format("{0}|{1}|{2}|{3}", fgRole, isOverlapping ? 1 : 0, _acroHwnd.ToInt64(), sb.ToInt64());
                if (force || fgChanged || zKey != _lastZPairKey)
                {
                    if (contextActive)
                    {
                        if (isOverlapping)
                        {
                            Native.SetWindowPos(sb, Native.HWND_TOPMOST, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW);
                            _lastTopmostState = true;
                        }
                        else
                        {
                            if (_lastTopmostState)
                            {
                                Native.SetWindowPos(sb, Native.HWND_NOTOPMOST, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                                _lastTopmostState = false;
                            }
                            if (fg == sb)
                            {
                                Native.SetWindowPos(_acroHwnd, sb, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                            }
                            else
                            {
                                Native.SetWindowPos(sb, _acroHwnd, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW);
                            }
                        }
                    }
                    else
                    {
                        if (_lastTopmostState)
                        {
                            Native.SetWindowPos(sb, Native.HWND_NOTOPMOST, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                            _lastTopmostState = false;
                        }
                        if (isOverlapping)
                        {
                            IntPtr sbZ = zAboveAcro != IntPtr.Zero ? zAboveAcro : Native.HWND_TOP;
                            Native.SetWindowPos(sb, sbZ, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE | Native.SWP_SHOWWINDOW);
                        }
                        else
                        {
                            Native.SetWindowPos(sb, _acroHwnd, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                        }
                    }
                    _lastZPairKey = zKey;
                }
            }

            // 4. Position handle pill cleanly along the split boundary
            int seamX = (sb != IntPtr.Zero && Native.IsWindowVisible(sb)) ? actualSb.Left : actualAcro.Right;
            int pillTopBound = (sb != IntPtr.Zero && Native.IsWindowVisible(sb)) ? actualSb.Top : actualAcro.Top;
            int pillBottomBound = (sb != IntPtr.Zero && Native.IsWindowVisible(sb)) ? actualSb.Bottom : actualAcro.Bottom;
            UpdatePillPositionOnly(seamX, pillTopBound, pillBottomBound, work, scale, contextActive, zAboveAcro);
            _lastAppliedPosKey = string.Format("{0},{1},{2},{3}", actualSb.Left, actualSb.Top, actualSb.Width, actualSb.Height);
        }

        private void OnSyncTick(object sender, EventArgs e)
        {
            SyncNow();
        }

        private void SyncNow()
        {
            if (_shuttingDown) return;

            if (_moveSizeHwnd != IntPtr.Zero)
            {
                if ((DateTime.UtcNow - _moveSizeStartUtc).TotalMilliseconds > 250 &&
                    !Native.IsInMoveSize(_moveSizeHwnd) &&
                    (Native.GetAsyncKeyState(Native.VK_LBUTTON) & 0x8000) == 0)
                {
                    FinishMoveSize();
                }
                else
                {
                    return;
                }
            }

            PruneDeadDockStates();

            IntPtr acro = FindActiveAcrobatWindow();
            if (acro == IntPtr.Zero)
            {
                ObserveAcrobatContextChange(IntPtr.Zero);
                if (_sidebarExpanded && !_standaloneMode && IsHubPdfPinnedQuick())
                {
                    _standaloneMode = true;
                    Logger.Info("Acrobat closed while local PDF is pinned; keeping sidebar open in standalone mode.");
                }
                if (_standaloneMode && _sidebarExpanded)
                {
                    HidePill();
                    _pillTopmostState = false;
                    IntPtr sbStandalone = FindSidebarWindow();
                    if (_isLaunchingSidebar)
                    {
                        if (sbStandalone != IntPtr.Zero)
                        {
                            _isLaunchingSidebar = false;
                            Native.ShowWindow(sbStandalone, Native.SW_SHOWNOACTIVATE);
                            Native.SetForegroundWindow(sbStandalone);
                        }
                        return;
                    }
                    if (sbStandalone == IntPtr.Zero || !Native.IsWindowVisible(sbStandalone))
                    {
                        _standaloneMode = false;
                        _sidebarExpanded = false;
                        UpdatePillVisual();
                    }
                    return;
                }
                HideSidebarForAcrobatHidden("acrobat-not-found");
                return;
            }

            if (_standaloneMode && _sidebarExpanded)
            {
                _standaloneMode = false;
                Logger.Info("Acrobat became available while in standalone mode; transitioning sidebar to docked mode.");
            }

            IntPtr prevAcro = _acroHwnd;
            _acroHwnd = acro;
            if (prevAcro != IntPtr.Zero && prevAcro != acro && _dockedStates.ContainsKey(prevAcro))
            {
                RestoreDockedAcrobat(prevAcro, false);
            }

            if (Native.IsIconic(acro))
            {
                HideSidebarForAcrobatHidden("acrobat-minimized");
                return;
            }

            ObserveAcrobatContextChange(acro);

            bool restoredFromHidden = _wasAcrobatHidden;
            if (restoredFromHidden)
            {
                _wasAcrobatHidden = false;
                _justRestoredUntilUtc = DateTime.UtcNow.AddMilliseconds(600);
                _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(500);
                Logger.Info("Acrobat restored; syncing pill/sidebar");
            }

            if (_isLaunchingSidebar)
            {
                IntPtr found = FindSidebarWindow();
                if (found != IntPtr.Zero)
                {
                    _isLaunchingSidebar = false;
                    _suppressExternalDetectUntilUtc = DateTime.UtcNow.AddMilliseconds(700);
                    PositionWindows(true);
                    Native.SetForegroundWindow(found);
                    if (_acroHwnd != IntPtr.Zero && Native.IsWindow(_acroHwnd) && !Native.IsIconic(_acroHwnd) && !_lastTopmostState)
                    {
                        Native.SetWindowPos(_acroHwnd, found, 0, 0, 0, 0, Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE);
                    }
                    return;
                }
            }
            else if (_sidebarExpanded)
            {
                IntPtr sb = FindSidebarWindow();
                if (sb == IntPtr.Zero)
                {
                    _sidebarExpanded = false;
                    _hasAppliedSb = false;
                    RestoreDockedAcrobat(_acroHwnd, true);
                    UpdatePillVisual();
                    PositionWindows(true);
                    return;
                }
                else if (Native.IsIconic(sb))
                {
                    if (restoredFromHidden || DateTime.UtcNow < _justRestoredUntilUtc)
                    {
                        Native.ShowWindowAsync(sb, Native.SW_RESTORE);
                        PositionWindows(true);
                        return;
                    }
                    else
                    {
                        HideSidebar();
                        return;
                    }
                }
            }

            PositionWindows(restoredFromHidden || (prevAcro != IntPtr.Zero && prevAcro != acro));
        }

        private void OnWindowClosed(object sender, EventArgs e)
        {
            _shuttingDown = true;
            _syncTimer.Stop();
            _dragSyncTimer.Stop();
            _contextHintTimer.Stop();
            CancelPendingHideSb();
            RestoreAllDockedAcrobatWindows(false);
            RestoreAllDwmTransitions();
            if (_fgHook != IntPtr.Zero)
            {
                try { Native.UnhookWinEvent(_fgHook); } catch { }
                _fgHook = IntPtr.Zero;
            }
            if (_minHook != IntPtr.Zero)
            {
                try { Native.UnhookWinEvent(_minHook); } catch { }
                _minHook = IntPtr.Zero;
            }
            if (_moveSizeHook != IntPtr.Zero)
            {
                try { Native.UnhookWinEvent(_moveSizeHook); } catch { }
                _moveSizeHook = IntPtr.Zero;
            }
            if (_iconBig != IntPtr.Zero)
            {
                try { Native.DestroyIcon(_iconBig); } catch { }
                _iconBig = IntPtr.Zero;
            }
            if (_iconSmall != IntPtr.Zero)
            {
                try { Native.DestroyIcon(_iconSmall); } catch { }
                _iconSmall = IntPtr.Zero;
            }
            if (_selfHwnd != IntPtr.Zero)
            {
                try { Native.UnregisterHotKey(_selfHwnd, Native.HOTKEY_ID); } catch { }
            }
            if (_activeSseReq != null)
            {
                try { _activeSseReq.Abort(); } catch { }
            }
            try
            {
                if (_browserProc != null && !_browserProc.HasExited)
                {
                    _browserProc.CloseMainWindow();
                }
            }
            catch { }
        }
    }

    public static class Program
    {
        private const string MUTEX_NAME = "Local\\GeminiOfficePdfSidebarMutex";
        private const string OPEN_EVENT_NAME = "Local\\GeminiOfficePdfSidebarOpen";
        private const string TOGGLE_EVENT_NAME = "Local\\GeminiOfficePdfSidebarToggle";

        [STAThread]
        public static void Main(string[] args)
        {
            bool openArg = false;
            bool toggleArg = false;
            if (args != null)
            {
                for (int i = 0; i < args.Length; i++)
                {
                    string a = (args[i] ?? "").Trim().ToLowerInvariant();
                    if (a == "--open") openArg = true;
                    if (a == "--toggle") toggleArg = true;
                }
            }

            bool createdNew;
            using (Mutex mutex = new Mutex(true, MUTEX_NAME, out createdNew))
            {
                if (!createdNew)
                {
                    try
                    {
                        if (toggleArg)
                        {
                            using (EventWaitHandle ev = EventWaitHandle.OpenExisting(TOGGLE_EVENT_NAME)) ev.Set();
                        }
                        else if (openArg)
                        {
                            using (EventWaitHandle ev = EventWaitHandle.OpenExisting(OPEN_EVENT_NAME)) ev.Set();
                        }
                    }
                    catch { }
                    return;
                }

                try
                {
                    ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
                    ServicePointManager.DefaultConnectionLimit = 16;
                }
                catch { }

                string hubUrl = Environment.GetEnvironmentVariable("GEMINI_OFFICE_HUB_URL");
                if (string.IsNullOrEmpty(hubUrl))
                {
                    hubUrl = "https://localhost:3443";
                }

                using (EventWaitHandle openEvent = new EventWaitHandle(false, EventResetMode.AutoReset, OPEN_EVENT_NAME))
                using (EventWaitHandle toggleEvent = new EventWaitHandle(false, EventResetMode.AutoReset, TOGGLE_EVENT_NAME))
                {
                    Application app = new Application();
                    app.ShutdownMode = ShutdownMode.OnExplicitShutdown;
                    HandleWindow win = new HandleWindow(openArg, openEvent, toggleEvent, hubUrl);
                    WindowInteropHelper helper = new WindowInteropHelper(win);
                    helper.EnsureHandle();
                    app.Run();
                }
            }
        }
    }
}
