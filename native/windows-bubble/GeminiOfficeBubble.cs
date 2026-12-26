using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Effects;
using System.Windows.Shapes;
using System.Windows.Threading;

namespace GeminiOfficeBubble
{
    public class SelectionState
    {
        public string Host = "";
        public bool HasSelection = false;
        public string Source = "";
        public string Label = "";
        public string Text = "";
        public string Kind = "text";
        public bool HasBoundsPt = false;
        public double BoundsLeftPt = 0;
        public double BoundsTopPt = 0;
        public double BoundsWidthPt = 0;
        public double BoundsHeightPt = 0;
        public long UpdatedAt = 0;
        public long GestureId = 0;
        public string Reason = "";
    }

    public static class Logger
    {
        private static readonly object SyncLock = new object();
        private static readonly string LogDir = System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".gemini-office",
            "logs"
        );
        private static readonly string LogFile = System.IO.Path.Combine(LogDir, "bubble.log");

        public static void Info(string message)
        {
            Write("INFO", message);
        }

        public static void Error(string message)
        {
            Write("ERROR", message);
        }

        private static void Write(string level, string message)
        {
            lock (SyncLock)
            {
                try
                {
                    if (!Directory.Exists(LogDir))
                    {
                        Directory.CreateDirectory(LogDir);
                    }
                    FileInfo fi = new FileInfo(LogFile);
                    if (fi.Exists && fi.Length > 2 * 1024 * 1024)
                    {
                        string prev = System.IO.Path.Combine(LogDir, "bubble.prev.log");
                        if (File.Exists(prev)) File.Delete(prev);
                        File.Move(LogFile, prev);
                    }
                    string line = string.Format("[{0:O}] [{1}] {2}{3}", DateTime.UtcNow, level, message, Environment.NewLine);
                    File.AppendAllText(LogFile, line, Encoding.UTF8);
                }
                catch
                {
                    // Never crash on logging
                }
            }
        }
    }

    internal static class NativeMethods
    {
        public const int WH_MOUSE_LL = 14;
        public const int WM_LBUTTONDOWN = 0x0201;
        public const int WM_LBUTTONUP = 0x0202;
        public const int WM_RBUTTONDOWN = 0x0204;
        public const int WM_RBUTTONUP = 0x0205;
        public const int WM_MOUSEWHEEL = 0x020A;
        public const int WM_MOUSEHWHEEL = 0x020E;
        public const uint WM_CANCELMODE = 0x001F;
        public const uint WM_KEYDOWN = 0x0100;
        public const uint WM_KEYUP = 0x0101;

        public const int GWL_EXSTYLE = -20;
        public const int GWL_STYLE = -16;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_TOPMOST = 0x00000008;
        public const int WS_EX_NOACTIVATE = 0x08000000;
        public const uint WS_POPUP = 0x80000000;

        public static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_SHOWWINDOW = 0x0040;
        public const uint SWP_HIDEWINDOW = 0x0080;
        public const uint SWP_FRAMECHANGED = 0x0020;

        public const uint MONITOR_DEFAULTTONEAREST = 0x00000002;
        public const int DWMWA_CLOAKED = 14;
        public const uint GA_ROOT = 2;
        public const int VK_SHIFT = 0x10;
        public const int VK_CONTROL = 0x11;
        public const int VK_MENU = 0x12;
        public const int VK_ESCAPE = 0x1B;
        public const ushort VK_C = 0x43;
        public const uint INPUT_KEYBOARD = 1;
        public const uint KEYEVENTF_KEYUP = 0x0002;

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
            public KEYBDINPUT ki;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct INPUT
        {
            public uint type;
            public INPUTUNION U;
        }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);

        [DllImport("user32.dll")]
        public static extern uint GetClipboardSequenceNumber();

        public delegate IntPtr LowLevelMouseProc(int nCode, IntPtr wParam, IntPtr lParam);
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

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

            public bool IntersectsWith(RECT other)
            {
                return Left < other.Right && Right > other.Left && Top < other.Bottom && Bottom > other.Top;
            }

            public int OverlapArea(RECT other)
            {
                int ox = Math.Max(0, Math.Min(Right, other.Right) - Math.Max(Left, other.Left));
                int oy = Math.Max(0, Math.Min(Bottom, other.Bottom) - Math.Max(Top, other.Top));
                return ox * oy;
            }

            public RECT Inflate(int px)
            {
                RECT r;
                r.Left = Left - px;
                r.Top = Top - px;
                r.Right = Right + px;
                r.Bottom = Bottom + px;
                return r;
            }

            public bool Contains(POINT pt)
            {
                return pt.X >= Left && pt.X <= Right && pt.Y >= Top && pt.Y <= Bottom;
            }

            public static RECT Intersect(RECT a, RECT b)
            {
                RECT r;
                r.Left = Math.Max(a.Left, b.Left);
                r.Top = Math.Max(a.Top, b.Top);
                r.Right = Math.Min(a.Right, b.Right);
                r.Bottom = Math.Min(a.Bottom, b.Bottom);
                if (r.Right < r.Left) r.Right = r.Left;
                if (r.Bottom < r.Top) r.Bottom = r.Top;
                return r;
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public uint mouseData;
            public uint flags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Auto)]
        public struct MONITORINFO
        {
            public int cbSize;
            public RECT rcMonitor;
            public RECT rcWork;
            public uint dwFlags;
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

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, LowLevelMouseProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("kernel32.dll")]
        public static extern uint GetCurrentThreadId();

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, [MarshalAs(UnmanagedType.Bool)] bool fAttach);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetFocus(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetGUIThreadInfo(uint idThread, ref GUITHREADINFO lpgui);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowEnabled(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern IntPtr WindowFromPoint(POINT point);

        [DllImport("user32.dll")]
        public static extern IntPtr GetParent(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll")]
        public static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        public static extern uint GetDoubleClickTime();

        [DllImport("user32.dll")]
        public static extern short GetAsyncKeyState(int vKey);

        [DllImport("user32.dll")]
        public static extern IntPtr MonitorFromPoint(POINT pt, uint dwFlags);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetMonitorInfo(IntPtr hMonitor, ref MONITORINFO lpmi);

        [DllImport("user32.dll")]
        public static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("shcore.dll")]
        public static extern int GetDpiForMonitor(IntPtr hmonitor, int dpiType, out uint dpiX, out uint dpiY);

        [DllImport("dwmapi.dll")]
        public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out int pvAttribute, int cbAttribute);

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
            StringBuilder sb = new StringBuilder(256);
            GetWindowText(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        public static bool IsWindowCloaked(IntPtr hWnd)
        {
            try
            {
                int cloaked = 0;
                int hr = DwmGetWindowAttribute(hWnd, DWMWA_CLOAKED, out cloaked, Marshal.SizeOf(typeof(int)));
                return hr == 0 && cloaked != 0;
            }
            catch
            {
                return false;
            }
        }

        public static double GetScaleAtPoint(POINT pt, IntPtr fallbackHwnd)
        {
            try
            {
                IntPtr hMon = MonitorFromPoint(pt, MONITOR_DEFAULTTONEAREST);
                if (hMon != IntPtr.Zero)
                {
                    uint dx, dy;
                    int hr = GetDpiForMonitor(hMon, 0, out dx, out dy);
                    if (hr == 0 && dx >= 72)
                    {
                        return dx / 96.0;
                    }
                }
            }
            catch
            {
                // Fallback below
            }

            try
            {
                if (fallbackHwnd != IntPtr.Zero)
                {
                    uint dpi = GetDpiForWindow(fallbackHwnd);
                    if (dpi >= 72) return dpi / 96.0;
                }
            }
            catch
            {
                // Default 1.0
            }

            return 1.0;
        }
    }

    public class BubbleWindow : Window
    {
        private const double SHADOW_MARGIN_DIP = 10.0;

        private readonly string _hubBaseUrl;
        private readonly JavaScriptSerializer _json = new JavaScriptSerializer();
        private readonly Stopwatch _clock = Stopwatch.StartNew();

        private IntPtr _hwnd = IntPtr.Zero;
        private IntPtr _mouseHook = IntPtr.Zero;
        private NativeMethods.LowLevelMouseProc _mouseProc;

        private volatile bool _shuttingDown = false;
        private HttpWebRequest _activeSseRequest = null;
        private Thread _sseThread = null;

        private SelectionState _latestSelection = new SelectionState();
        private readonly object _selLock = new object();
        private readonly Dictionary<string, long> _lastSelectionUpdatedAtByHost = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);

        private struct CachedHostEntry
        {
            public string Host;
            public long ExpiresAtTick;
        }
        private readonly Dictionary<uint, CachedHostEntry> _officePidCache = new Dictionary<uint, CachedHostEntry>();

        private enum ProbeState
        {
            Idle,
            InFlight,
            Probed,
            Deferred,
            NoListener,
            Failed
        }

        private enum GestureTrigger
        {
            Left,
            RightClick
        }

        // Gesture tracking
        private NativeMethods.POINT _mouseDownPt;
        private long _mouseDownTick = 0;
        private bool _mouseDownInOfficeDoc = false;
        private uint _mouseDownOfficePid = 0;
        private IntPtr _mouseDownOfficeRootHwnd = IntPtr.Zero;
        private string _mouseDownHost = "";
        private NativeMethods.POINT _rightDownPt;
        private bool _rightDownInOfficeDoc = false;
        private uint _rightDownOfficePid = 0;
        private IntPtr _rightDownOfficeRootHwnd = IntPtr.Zero;
        private string _rightDownHost = "";
        private NativeMethods.POINT _prevMouseUpPt;
        private long _prevMouseUpTick = 0;

        private long _nextGestureId = 0;
        private long _pendingGestureId = 0;
        private long _pendingGestureTick = 0;
        private ProbeState _pendingProbeState = ProbeState.Idle;
        private GestureTrigger _pendingTrigger = GestureTrigger.Left;
        private NativeMethods.POINT _pendingAnchorPx;
        private int _pendingMinY = 0;
        private int _pendingMaxY = 0;
        private uint _pendingOfficePid = 0;
        private IntPtr _pendingOfficeHwnd = IntPtr.Zero;
        private string _pendingHost = "";

        private enum ExpandedMode
        {
            None,
            Ask,
            Comment
        }

        private enum PillSegment
        {
            Left,
            Middle,
            Right
        }

        // Active display state
        private bool _isCompactShown = false;
        private ExpandedMode _expandedMode = ExpandedMode.None;
        private bool IsExpanded { get { return _expandedMode != ExpandedMode.None; } }
        private bool _changingWindowMode = false;
        private NativeMethods.POINT _shownAnchorPx;
        private int _shownMinY = 0;
        private int _shownMaxY = 0;
        private uint _shownOfficePid = 0;
        private IntPtr _shownOfficeHwnd = IntPtr.Zero;
        private string _shownHost = "";
        private GestureTrigger _shownTrigger = GestureTrigger.Left;
        private bool _shownShapeRectValid = false;
        private NativeMethods.RECT _shownShapeRect;
        private string _askHost = "";
        private IntPtr _askOfficeHwnd = IntPtr.Zero;
        private SelectionState _expandedSelection = null;
        private int _antiOverlapAttempts = 0;

        // Timers
        private readonly DispatcherTimer _gestureSettleTimer;
        private readonly DispatcherTimer _gestureExpireTimer;
        private readonly DispatcherTimer _antiOverlapTimer;
        private readonly DispatcherTimer _watchTimer;

        // UI Elements
        private readonly Border _compactPanel;
        private readonly Border _askPanel;
        private readonly TextBox _askInputBox;
        private readonly Border _commentPanel;
        private readonly TextBox _commentInputBox;
        private readonly TextBlock _commentPlaceholder;

        private static readonly Brush BrushWhite = new SolidColorBrush(Color.FromRgb(255, 255, 255));
        private static readonly Brush BrushBorder = new SolidColorBrush(Color.FromRgb(203, 213, 225)); // slate-300
        private static readonly Brush BrushDivider = new SolidColorBrush(Color.FromRgb(226, 232, 240)); // slate-200
        private static readonly Brush BrushText = new SolidColorBrush(Color.FromRgb(15, 23, 42)); // slate-900
        private static readonly Brush BrushMuted = new SolidColorBrush(Color.FromRgb(100, 116, 139)); // slate-500
        private static readonly Brush BrushHover = new SolidColorBrush(Color.FromRgb(241, 245, 249)); // slate-100
        private static readonly Brush BrushBlue = new SolidColorBrush(Color.FromRgb(37, 99, 235)); // blue-600
        private static readonly Brush BrushBlueHover = new SolidColorBrush(Color.FromRgb(29, 78, 216)); // blue-700
        private static readonly Brush BrushChipBg = new SolidColorBrush(Color.FromRgb(248, 250, 252)); // slate-50
        private static readonly Brush BrushChipHover = new SolidColorBrush(Color.FromRgb(239, 246, 255)); // blue-50
        private static readonly Brush BrushChipBorder = new SolidColorBrush(Color.FromRgb(203, 213, 225));
        private static readonly Brush BrushChipHoverBorder = new SolidColorBrush(Color.FromRgb(96, 165, 250));
        private static readonly FontFamily UiFont = new FontFamily("Microsoft YaHei UI, Microsoft YaHei, Segoe UI");

        public BubbleWindow(string hubBaseUrl)
        {
            _hubBaseUrl = hubBaseUrl.TrimEnd('/');

            Title = "Gemini Office Selection Bubble";
            WindowStyle = WindowStyle.None;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            ShowInTaskbar = false;
            ShowActivated = false;
            Topmost = true;
            ResizeMode = ResizeMode.NoResize;
            SizeToContent = SizeToContent.WidthAndHeight;
            FontFamily = UiFont;

            Grid root = new Grid();
            root.Margin = new Thickness(SHADOW_MARGIN_DIP);

            _compactPanel = BuildCompactPanel();
            _askPanel = BuildAskPanel(out _askInputBox);
            _askPanel.Visibility = Visibility.Collapsed;
            _commentPanel = BuildCommentPanel(out _commentInputBox, out _commentPlaceholder);
            _commentPanel.Visibility = Visibility.Collapsed;

            root.Children.Add(_compactPanel);
            root.Children.Add(_askPanel);
            root.Children.Add(_commentPanel);
            Content = root;

            _gestureSettleTimer = new DispatcherTimer();
            _gestureSettleTimer.Interval = TimeSpan.FromMilliseconds(240);
            _gestureSettleTimer.Tick += OnGestureSettleTick;

            _gestureExpireTimer = new DispatcherTimer();
            _gestureExpireTimer.Interval = TimeSpan.FromMilliseconds(2500);
            _gestureExpireTimer.Tick += OnGestureExpireTick;

            _antiOverlapTimer = new DispatcherTimer();
            _antiOverlapTimer.Interval = TimeSpan.FromMilliseconds(90);
            _antiOverlapTimer.Tick += OnAntiOverlapTick;

            _watchTimer = new DispatcherTimer();
            _watchTimer.Interval = TimeSpan.FromMilliseconds(120);
            _watchTimer.Tick += OnWatchTick;

            SourceInitialized += OnSourceInitialized;
            SizeChanged += OnWindowSizeChanged;
            Deactivated += OnWindowDeactivated;
            Closed += OnWindowClosed;
        }

        private static DropShadowEffect CreateCardShadow()
        {
            DropShadowEffect shadow = new DropShadowEffect();
            shadow.Color = Color.FromRgb(15, 23, 42);
            shadow.BlurRadius = 14;
            shadow.ShadowDepth = 3;
            shadow.Direction = 270;
            shadow.Opacity = 0.16;
            return shadow;
        }

        private static FrameworkElement CreateGeminiSparkle(double size)
        {
            Viewbox vb = new Viewbox();
            vb.Width = size;
            vb.Height = size;
            vb.VerticalAlignment = VerticalAlignment.Center;

            Canvas canvas = new Canvas();
            canvas.Width = 24;
            canvas.Height = 24;

            LinearGradientBrush grad = new LinearGradientBrush();
            grad.StartPoint = new Point(0, 0);
            grad.EndPoint = new Point(1, 1);
            grad.GradientStops.Add(new GradientStop(Color.FromRgb(0xEA, 0x43, 0x35), 0.0));
            grad.GradientStops.Add(new GradientStop(Color.FromRgb(0xFB, 0xBC, 0x04), 0.35));
            grad.GradientStops.Add(new GradientStop(Color.FromRgb(0x34, 0xA8, 0x53), 0.65));
            grad.GradientStops.Add(new GradientStop(Color.FromRgb(0x42, 0x85, 0xF4), 1.0));

            System.Windows.Shapes.Path path = new System.Windows.Shapes.Path();
            path.Data = Geometry.Parse("M12 1.5C12.9 7.4 16.6 11.1 22.5 12C16.6 12.9 12.9 16.6 12 22.5C11.1 16.6 7.4 12.9 1.5 12C7.4 11.1 11.1 7.4 12 1.5Z");
            path.Fill = grad;

            canvas.Children.Add(path);
            vb.Child = canvas;
            return vb;
        }

        private static FrameworkElement CreateCommentIcon(double size, Brush strokeBrush)
        {
            Viewbox vb = new Viewbox();
            vb.Width = size;
            vb.Height = size;
            vb.VerticalAlignment = VerticalAlignment.Center;

            Canvas canvas = new Canvas();
            canvas.Width = 24;
            canvas.Height = 24;

            System.Windows.Shapes.Path bubblePath = new System.Windows.Shapes.Path();
            bubblePath.Data = Geometry.Parse("M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z");
            bubblePath.Stroke = strokeBrush;
            bubblePath.StrokeThickness = 2.1;
            bubblePath.StrokeLineJoin = PenLineJoin.Round;
            bubblePath.StrokeStartLineCap = PenLineCap.Round;
            bubblePath.StrokeEndLineCap = PenLineCap.Round;
            bubblePath.Fill = Brushes.Transparent;

            System.Windows.Shapes.Path linesPath = new System.Windows.Shapes.Path();
            linesPath.Data = Geometry.Parse("M8 8h8M8 12h5");
            linesPath.Stroke = strokeBrush;
            linesPath.StrokeThickness = 2.0;
            linesPath.StrokeStartLineCap = PenLineCap.Round;
            linesPath.StrokeEndLineCap = PenLineCap.Round;

            canvas.Children.Add(bubblePath);
            canvas.Children.Add(linesPath);
            vb.Child = canvas;
            return vb;
        }

        private static Border CreatePillDivider()
        {
            Border divider = new Border();
            divider.Width = 1;
            divider.Height = 16;
            divider.Background = BrushDivider;
            divider.VerticalAlignment = VerticalAlignment.Center;
            return divider;
        }

        private Border BuildCompactPanel()
        {
            Border pill = new Border();
            pill.Background = BrushWhite;
            pill.BorderBrush = BrushBorder;
            pill.BorderThickness = new Thickness(1);
            pill.CornerRadius = new CornerRadius(17);
            pill.Effect = CreateCardShadow();
            pill.SnapsToDevicePixels = true;

            StackPanel row = new StackPanel();
            row.Orientation = Orientation.Horizontal;
            row.VerticalAlignment = VerticalAlignment.Center;

            // Quote button
            Border quoteBtn = CreatePillSegmentButton(PillSegment.Left, "将选区添加到侧边栏引用（支持多处累积引用）");
            StackPanel quoteContent = new StackPanel();
            quoteContent.Orientation = Orientation.Horizontal;
            quoteContent.VerticalAlignment = VerticalAlignment.Center;
            FrameworkElement sparkle = CreateGeminiSparkle(13);
            sparkle.Margin = new Thickness(0, 0, 5, 0);
            TextBlock quoteText = new TextBlock();
            quoteText.Text = "引用";
            quoteText.FontSize = 12.5;
            quoteText.FontWeight = FontWeights.Medium;
            quoteText.Foreground = BrushText;
            quoteText.VerticalAlignment = VerticalAlignment.Center;
            quoteContent.Children.Add(sparkle);
            quoteContent.Children.Add(quoteText);
            quoteBtn.Child = quoteContent;
            quoteBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                HandleQuoteClick();
            };

            // Comment button
            Border commentBtn = CreatePillSegmentButton(PillSegment.Middle, "添加评论并暂存到侧边栏（可在文档多处累积后一并发送）");
            StackPanel commentContent = new StackPanel();
            commentContent.Orientation = Orientation.Horizontal;
            commentContent.VerticalAlignment = VerticalAlignment.Center;
            FrameworkElement commentIcon = CreateCommentIcon(13, BrushBlue);
            commentIcon.Margin = new Thickness(0, 0, 5, 0);
            TextBlock commentText = new TextBlock();
            commentText.Text = "评论";
            commentText.FontSize = 12.5;
            commentText.FontWeight = FontWeights.Medium;
            commentText.Foreground = BrushText;
            commentText.VerticalAlignment = VerticalAlignment.Center;
            commentContent.Children.Add(commentIcon);
            commentContent.Children.Add(commentText);
            commentBtn.Child = commentContent;
            commentBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                HandleExpandCommentClick();
            };

            // Ask button
            Border askBtn = CreatePillSegmentButton(PillSegment.Right, "打开快捷提问框（支持输入或一键解释/润色/总结/翻译）");
            StackPanel askContent = new StackPanel();
            askContent.Orientation = Orientation.Horizontal;
            askContent.VerticalAlignment = VerticalAlignment.Center;
            TextBlock askText = new TextBlock();
            askText.Text = "提问";
            askText.FontSize = 12.5;
            askText.FontWeight = FontWeights.Medium;
            askText.Foreground = BrushText;
            askText.VerticalAlignment = VerticalAlignment.Center;
            askContent.Children.Add(askText);
            askBtn.Child = askContent;
            askBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                HandleExpandAskClick();
            };

            row.Children.Add(quoteBtn);
            row.Children.Add(CreatePillDivider());
            row.Children.Add(commentBtn);
            row.Children.Add(CreatePillDivider());
            row.Children.Add(askBtn);

            pill.Child = row;
            return pill;
        }

        private Border CreatePillSegmentButton(PillSegment segment, string tooltip)
        {
            Border b = new Border();
            b.Background = Brushes.Transparent;
            if (segment == PillSegment.Left)
            {
                b.Padding = new Thickness(11, 5, 10, 5);
                b.CornerRadius = new CornerRadius(16, 0, 0, 16);
            }
            else if (segment == PillSegment.Middle)
            {
                b.Padding = new Thickness(10, 5, 10, 5);
                b.CornerRadius = new CornerRadius(0);
            }
            else
            {
                b.Padding = new Thickness(10, 5, 12, 5);
                b.CornerRadius = new CornerRadius(0, 16, 16, 0);
            }
            b.Cursor = Cursors.Hand;
            b.ToolTip = tooltip;
            b.MouseEnter += delegate(object s, MouseEventArgs e) { b.Background = BrushHover; };
            b.MouseLeave += delegate(object s, MouseEventArgs e) { b.Background = Brushes.Transparent; };
            return b;
        }

        private Border BuildAskPanel(out TextBox inputBox)
        {
            Border card = new Border();
            card.Width = 326;
            card.Background = BrushWhite;
            card.BorderBrush = BrushBorder;
            card.BorderThickness = new Thickness(1);
            card.CornerRadius = new CornerRadius(12);
            card.Effect = CreateCardShadow();
            card.Padding = new Thickness(10, 8, 10, 9);
            card.SnapsToDevicePixels = true;

            StackPanel stack = new StackPanel();

            // Header hint row (consistent with Comment panel)
            Grid header = new Grid();
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            header.Margin = new Thickness(0, 0, 0, 6);

            FrameworkElement icon = CreateGeminiSparkle(12);
            icon.Margin = new Thickness(0, 0, 5, 0);
            Grid.SetColumn(icon, 0);

            TextBlock titleText = new TextBlock();
            titleText.Text = "提问";
            titleText.FontSize = 11.5;
            titleText.FontWeight = FontWeights.Bold;
            titleText.Foreground = BrushText;
            titleText.VerticalAlignment = VerticalAlignment.Center;
            Grid.SetColumn(titleText, 1);

            TextBlock hintText = new TextBlock();
            hintText.Text = "Enter 发送，Shift+Enter 换行";
            hintText.FontSize = 11.5;
            hintText.Foreground = BrushMuted;
            hintText.TextTrimming = TextTrimming.CharacterEllipsis;
            hintText.VerticalAlignment = VerticalAlignment.Center;
            hintText.Margin = new Thickness(14, 0, 0, 0);
            Grid.SetColumn(hintText, 2);

            Border closeBtn = new Border();
            closeBtn.Width = 20;
            closeBtn.Height = 20;
            closeBtn.CornerRadius = new CornerRadius(5);
            closeBtn.Background = Brushes.Transparent;
            closeBtn.Cursor = Cursors.Hand;
            closeBtn.Margin = new Thickness(6, 0, 0, 0);
            TextBlock closeGlyph = new TextBlock();
            closeGlyph.Text = "×";
            closeGlyph.FontSize = 14;
            closeGlyph.Foreground = BrushMuted;
            closeGlyph.HorizontalAlignment = HorizontalAlignment.Center;
            closeGlyph.VerticalAlignment = VerticalAlignment.Center;
            closeGlyph.Margin = new Thickness(0, -1, 0, 0);
            closeBtn.Child = closeGlyph;
            closeBtn.MouseEnter += delegate(object s, MouseEventArgs e) { closeBtn.Background = BrushHover; };
            closeBtn.MouseLeave += delegate(object s, MouseEventArgs e) { closeBtn.Background = Brushes.Transparent; };
            closeBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                HideBubble(true);
            };
            Grid.SetColumn(closeBtn, 3);

            header.Children.Add(icon);
            header.Children.Add(titleText);
            header.Children.Add(hintText);
            header.Children.Add(closeBtn);
            stack.Children.Add(header);

            // Input row
            Grid inputRow = new Grid();
            inputRow.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            inputRow.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

            Border inputBorder = new Border();
            inputBorder.Background = BrushChipBg;
            inputBorder.BorderBrush = BrushBorder;
            inputBorder.BorderThickness = new Thickness(1);
            inputBorder.CornerRadius = new CornerRadius(8);
            inputBorder.Padding = new Thickness(7, 5, 7, 5);

            inputBox = new TextBox();
            inputBox.BorderThickness = new Thickness(0);
            inputBox.Background = Brushes.Transparent;
            inputBox.FontSize = 12.5;
            inputBox.Foreground = BrushText;
            inputBox.AcceptsReturn = true;
            inputBox.TextWrapping = TextWrapping.Wrap;
            inputBox.MaxHeight = 110;
            inputBox.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            inputBox.VerticalContentAlignment = VerticalAlignment.Top;
            inputBox.PreviewKeyDown += OnAskInputPreviewKeyDown;
            inputBorder.Child = inputBox;
            Grid.SetColumn(inputBorder, 0);

            Border sendBtn = new Border();
            sendBtn.Background = BrushBlue;
            sendBtn.CornerRadius = new CornerRadius(8);
            sendBtn.Padding = new Thickness(11, 5, 11, 5);
            sendBtn.Margin = new Thickness(6, 0, 0, 0);
            sendBtn.Cursor = Cursors.Hand;
            sendBtn.VerticalAlignment = VerticalAlignment.Bottom;
            TextBlock sendText = new TextBlock();
            sendText.Text = "发送";
            sendText.FontSize = 12;
            sendText.FontWeight = FontWeights.Medium;
            sendText.Foreground = BrushWhite;
            sendText.VerticalAlignment = VerticalAlignment.Center;
            sendText.HorizontalAlignment = HorizontalAlignment.Center;
            sendBtn.Child = sendText;
            sendBtn.MouseEnter += delegate(object s, MouseEventArgs e) { sendBtn.Background = BrushBlueHover; };
            sendBtn.MouseLeave += delegate(object s, MouseEventArgs e) { sendBtn.Background = BrushBlue; };
            sendBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                SubmitAskPrompt(_askInputBox.Text);
            };
            Grid.SetColumn(sendBtn, 1);

            inputRow.Children.Add(inputBorder);
            inputRow.Children.Add(sendBtn);
            stack.Children.Add(inputRow);

            // Quick action chips row
            WrapPanel chips = new WrapPanel();
            chips.Margin = new Thickness(0, 7, 0, 0);
            chips.Children.Add(CreateQuickChip("解释", "请用简洁清晰的中文解释这段内容。"));
            chips.Children.Add(CreateQuickChip("润色", "请润色这段文字，使其更专业流畅，保留原意。"));
            chips.Children.Add(CreateQuickChip("总结", "请提炼并总结这段内容的核心要点。"));
            chips.Children.Add(CreateQuickChip("翻译", "请将这段内容准确自然地翻译为中英双语对照（中文译英文，英文译中文）。"));
            stack.Children.Add(chips);

            card.Child = stack;
            return card;
        }

        private Border CreateQuickChip(string label, string prompt)
        {
            Border chip = new Border();
            chip.Background = BrushChipBg;
            chip.BorderBrush = BrushChipBorder;
            chip.BorderThickness = new Thickness(1);
            chip.CornerRadius = new CornerRadius(10);
            chip.Padding = new Thickness(9, 2.5, 9, 2.5);
            chip.Margin = new Thickness(0, 0, 6, 0);
            chip.Cursor = Cursors.Hand;

            TextBlock tb = new TextBlock();
            tb.Text = label;
            tb.FontSize = 11.5;
            tb.Foreground = BrushText;
            chip.Child = tb;

            chip.MouseEnter += delegate(object s, MouseEventArgs e)
            {
                chip.Background = BrushChipHover;
                chip.BorderBrush = BrushChipHoverBorder;
            };
            chip.MouseLeave += delegate(object s, MouseEventArgs e)
            {
                chip.Background = BrushChipBg;
                chip.BorderBrush = BrushChipBorder;
            };
            chip.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                SubmitAskPrompt(prompt);
            };
            return chip;
        }

        private Border BuildCommentPanel(out TextBox inputBox, out TextBlock placeholderText)
        {
            Border card = new Border();
            card.Width = 336;
            card.Background = BrushWhite;
            card.BorderBrush = BrushBorder;
            card.BorderThickness = new Thickness(1);
            card.CornerRadius = new CornerRadius(12);
            card.Effect = CreateCardShadow();
            card.Padding = new Thickness(10, 8, 10, 9);
            card.SnapsToDevicePixels = true;

            StackPanel stack = new StackPanel();

            // Header preview row
            Grid header = new Grid();
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            header.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            header.Margin = new Thickness(0, 0, 0, 6);

            FrameworkElement icon = CreateCommentIcon(13, BrushBlue);
            icon.Margin = new Thickness(0, 0, 5, 0);
            Grid.SetColumn(icon, 0);

            TextBlock titleText = new TextBlock();
            titleText.Text = "评论";
            titleText.FontSize = 11.5;
            titleText.FontWeight = FontWeights.Bold;
            titleText.Foreground = BrushText;
            titleText.VerticalAlignment = VerticalAlignment.Center;
            Grid.SetColumn(titleText, 1);

            TextBlock hintText = new TextBlock();
            hintText.Text = "Enter 添加，Shift+Enter 换行";
            hintText.FontSize = 11.5;
            hintText.Foreground = BrushMuted;
            hintText.TextTrimming = TextTrimming.CharacterEllipsis;
            hintText.VerticalAlignment = VerticalAlignment.Center;
            hintText.Margin = new Thickness(14, 0, 0, 0);
            Grid.SetColumn(hintText, 2);

            Border closeBtn = new Border();
            closeBtn.Width = 20;
            closeBtn.Height = 20;
            closeBtn.CornerRadius = new CornerRadius(5);
            closeBtn.Background = Brushes.Transparent;
            closeBtn.Cursor = Cursors.Hand;
            closeBtn.Margin = new Thickness(6, 0, 0, 0);
            TextBlock closeGlyph = new TextBlock();
            closeGlyph.Text = "×";
            closeGlyph.FontSize = 14;
            closeGlyph.Foreground = BrushMuted;
            closeGlyph.HorizontalAlignment = HorizontalAlignment.Center;
            closeGlyph.VerticalAlignment = VerticalAlignment.Center;
            closeGlyph.Margin = new Thickness(0, -1, 0, 0);
            closeBtn.Child = closeGlyph;
            closeBtn.MouseEnter += delegate(object s, MouseEventArgs e) { closeBtn.Background = BrushHover; };
            closeBtn.MouseLeave += delegate(object s, MouseEventArgs e) { closeBtn.Background = Brushes.Transparent; };
            closeBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                HideBubble(true);
            };
            Grid.SetColumn(closeBtn, 3);

            header.Children.Add(icon);
            header.Children.Add(titleText);
            header.Children.Add(hintText);
            header.Children.Add(closeBtn);
            stack.Children.Add(header);

            // Multi-line comment input box with placeholder
            Border inputBorder = new Border();
            inputBorder.Background = BrushChipBg;
            inputBorder.BorderBrush = BrushBorder;
            inputBorder.BorderThickness = new Thickness(1);
            inputBorder.CornerRadius = new CornerRadius(8);
            inputBorder.Padding = new Thickness(8, 6, 8, 6);

            Grid inputOverlay = new Grid();

            TextBlock ph = new TextBlock();
            ph.Text = "输入评论或修改意见…";
            ph.FontSize = 12;
            ph.Foreground = BrushMuted;
            ph.IsHitTestVisible = false;
            ph.TextWrapping = TextWrapping.Wrap;
            ph.Margin = new Thickness(2, 1, 2, 0);
            placeholderText = ph;

            TextBox box = new TextBox();
            box.BorderThickness = new Thickness(0);
            box.Background = Brushes.Transparent;
            box.FontSize = 12.5;
            box.Foreground = BrushText;
            box.AcceptsReturn = true;
            box.TextWrapping = TextWrapping.Wrap;
            box.MinHeight = 46;
            box.MaxHeight = 110;
            box.VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            box.PreviewKeyDown += OnCommentInputPreviewKeyDown;
            box.TextChanged += delegate(object s, TextChangedEventArgs e)
            {
                ph.Visibility = string.IsNullOrEmpty(box.Text) ? Visibility.Visible : Visibility.Collapsed;
            };
            inputBox = box;

            inputOverlay.Children.Add(ph);
            inputOverlay.Children.Add(box);
            inputBorder.Child = inputOverlay;
            stack.Children.Add(inputBorder);

            // Footer row: Add Comment button aligned right
            Border addBtn = new Border();
            addBtn.Background = BrushBlue;
            addBtn.CornerRadius = new CornerRadius(8);
            addBtn.Padding = new Thickness(11, 5, 11, 5);
            addBtn.Margin = new Thickness(0, 7, 0, 0);
            addBtn.HorizontalAlignment = HorizontalAlignment.Right;
            addBtn.Cursor = Cursors.Hand;
            TextBlock addText = new TextBlock();
            addText.Text = "添加评论";
            addText.FontSize = 12;
            addText.FontWeight = FontWeights.Medium;
            addText.Foreground = BrushWhite;
            addText.VerticalAlignment = VerticalAlignment.Center;
            addText.HorizontalAlignment = HorizontalAlignment.Center;
            addBtn.Child = addText;
            addBtn.MouseEnter += delegate(object s, MouseEventArgs e) { addBtn.Background = BrushBlueHover; };
            addBtn.MouseLeave += delegate(object s, MouseEventArgs e) { addBtn.Background = BrushBlue; };
            addBtn.MouseLeftButtonUp += delegate(object s, MouseButtonEventArgs e)
            {
                e.Handled = true;
                SubmitComment(_commentInputBox.Text);
            };
            stack.Children.Add(addBtn);

            card.Child = stack;
            return card;
        }

        private void OnSourceInitialized(object sender, EventArgs e)
        {
            WindowInteropHelper helper = new WindowInteropHelper(this);
            _hwnd = helper.Handle;

            int ex = NativeMethods.GetWindowLong(_hwnd, NativeMethods.GWL_EXSTYLE);
            ex |= NativeMethods.WS_EX_TOOLWINDOW | NativeMethods.WS_EX_TOPMOST | NativeMethods.WS_EX_NOACTIVATE;
            NativeMethods.SetWindowLong(_hwnd, NativeMethods.GWL_EXSTYLE, ex);

            InstallMouseHook();
            StartSseListener();
            Logger.Info("BubbleWindow initialized (hub=" + _hubBaseUrl + ")");
        }

        private void InstallMouseHook()
        {
            _mouseProc = LowLevelMouseCallback;
            using (Process curProcess = Process.GetCurrentProcess())
            using (ProcessModule curModule = curProcess.MainModule)
            {
                _mouseHook = NativeMethods.SetWindowsHookEx(
                    NativeMethods.WH_MOUSE_LL,
                    _mouseProc,
                    NativeMethods.GetModuleHandle(curModule.ModuleName),
                    0
                );
            }
            if (_mouseHook == IntPtr.Zero)
            {
                Logger.Error("SetWindowsHookEx(WH_MOUSE_LL) failed, err=" + Marshal.GetLastWin32Error());
            }
        }

        private IntPtr LowLevelMouseCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0 && !_shuttingDown)
            {
                int msg = wParam.ToInt32();
                if (msg == NativeMethods.WM_LBUTTONDOWN ||
                    msg == NativeMethods.WM_LBUTTONUP ||
                    msg == NativeMethods.WM_RBUTTONDOWN ||
                    msg == NativeMethods.WM_RBUTTONUP ||
                    msg == NativeMethods.WM_MOUSEWHEEL ||
                    msg == NativeMethods.WM_MOUSEHWHEEL)
                {
                    NativeMethods.MSLLHOOKSTRUCT info = (NativeMethods.MSLLHOOKSTRUCT)Marshal.PtrToStructure(
                        lParam,
                        typeof(NativeMethods.MSLLHOOKSTRUCT)
                    );
                    NativeMethods.POINT pt = info.pt;
                    long tick = _clock.ElapsedMilliseconds;
                    Dispatcher.BeginInvoke(new Action(delegate { HandleMouseEvent(msg, pt, tick); }), DispatcherPriority.Input);
                }
            }
            return NativeMethods.CallNextHookEx(_mouseHook, nCode, wParam, lParam);
        }

        private static string GetOfficeHostForProcess(string procName)
        {
            if (string.IsNullOrEmpty(procName)) return "";
            string upper = procName.ToUpperInvariant();
            if (upper == "WINWORD") return "word";
            if (upper == "EXCEL") return "excel";
            if (upper == "POWERPNT") return "powerpoint";
            if (upper == "ACROBAT" || upper == "ACRORD32") return "pdf";
            return "";
        }

        private bool IsPointInsideSelf(NativeMethods.POINT pt)
        {
            if (_hwnd == IntPtr.Zero || (!(_isCompactShown || IsExpanded))) return false;
            NativeMethods.RECT r;
            if (!NativeMethods.GetWindowRect(_hwnd, out r)) return false;
            return pt.X >= r.Left && pt.X <= r.Right && pt.Y >= r.Top && pt.Y <= r.Bottom;
        }

        private bool IsPointInsideOfficeDocumentArea(NativeMethods.POINT pt, uint officePid, IntPtr fgHwnd)
        {
            NativeMethods.RECT fgRect;
            if (!NativeMethods.GetWindowRect(fgHwnd, out fgRect)) return false;

            double scale = NativeMethods.GetScaleAtPoint(pt, fgHwnd);
            string procHost = GetOfficeHostByPid(officePid);
            if (string.Equals(procHost, "pdf", StringComparison.OrdinalIgnoreCase))
            {
                if (pt.Y < fgRect.Top + (int)(78 * scale)) return false;
                IntPtr pdfHit = NativeMethods.WindowFromPoint(pt);
                if (pdfHit == IntPtr.Zero) return false;
                uint pdfHitPid;
                NativeMethods.GetWindowThreadProcessId(pdfHit, out pdfHitPid);
                if (pdfHitPid != officePid) return false;

                int minW = (int)Math.Round(240 * scale);
                int minH = (int)Math.Round(160 * scale);
                IntPtr curPdf = pdfHit;
                int dPdf = 0;
                while (curPdf != IntPtr.Zero && dPdf < 10)
                {
                    string cls = NativeMethods.GetClassNameStr(curPdf);
                    if (string.Equals(cls, "AVL_AVView", StringComparison.OrdinalIgnoreCase))
                    {
                        NativeMethods.RECT r;
                        if (NativeMethods.GetWindowRect(curPdf, out r) && r.Width >= minW && r.Height >= minH)
                        {
                            return true;
                        }
                    }
                    if (curPdf == fgHwnd) break;
                    curPdf = NativeMethods.GetParent(curPdf);
                    dPdf++;
                }
                return false;
            }

            // Ignore title bar / quick access toolbar area
            if (pt.Y < fgRect.Top + (int)(44 * scale)) return false;

            IntPtr hit = NativeMethods.WindowFromPoint(pt);
            if (hit == IntPtr.Zero) return false;

            uint hitPid;
            NativeMethods.GetWindowThreadProcessId(hit, out hitPid);
            // Ignore WebView2 taskpane (msedgewebview2.exe) or any other process popup
            if (hitPid != officePid) return false;

            IntPtr cur = hit;
            int depth = 0;
            while (cur != IntPtr.Zero && depth < 10)
            {
                string cls = NativeMethods.GetClassNameStr(cur);
                if (!string.IsNullOrEmpty(cls))
                {
                    if (cls.IndexOf("NetUI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        cls.IndexOf("Net UI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        cls.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        cls.IndexOf("Chrome_WidgetWin", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        cls.IndexOf("ScrollBar", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        cls.IndexOf("ReBarWindow32", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return false;
                    }
                }
                if (cur == fgHwnd) break;
                cur = NativeMethods.GetParent(cur);
                depth++;
            }

            return true;
        }

        private string GetOfficeHostByPid(uint pid)
        {
            if (pid == 0) return "";
            long now = _clock.ElapsedMilliseconds;
            CachedHostEntry cached;
            if (_officePidCache.TryGetValue(pid, out cached) && now < cached.ExpiresAtTick)
            {
                return cached.Host;
            }

            string host = "";
            try
            {
                using (Process p = Process.GetProcessById((int)pid))
                {
                    host = GetOfficeHostForProcess(p.ProcessName);
                }
            }
            catch
            {
                host = "";
            }

            CachedHostEntry entry;
            entry.Host = host;
            entry.ExpiresAtTick = now + (string.IsNullOrEmpty(host) ? 3000 : 15000);
            _officePidCache[pid] = entry;
            if (_officePidCache.Count > 128)
            {
                _officePidCache.Clear();
            }
            return host;
        }

        private bool TryGetOfficeWindowAtPoint(NativeMethods.POINT pt, out IntPtr rootHwnd, out uint officePid, out string host)
        {
            rootHwnd = IntPtr.Zero;
            officePid = 0;
            host = "";

            IntPtr hit = NativeMethods.WindowFromPoint(pt);
            if (hit == IntPtr.Zero) return false;

            IntPtr root = NativeMethods.GetAncestor(hit, NativeMethods.GA_ROOT);
            if (root == IntPtr.Zero) root = hit;

            uint pid;
            NativeMethods.GetWindowThreadProcessId(root, out pid);
            if (pid == 0) return false;

            string resolvedHost = GetOfficeHostByPid(pid);
            if (string.IsNullOrEmpty(resolvedHost)) return false;

            rootHwnd = root;
            officePid = pid;
            host = resolvedHost;
            return true;
        }

        private bool TryGetForegroundOffice(out IntPtr fgHwnd, out uint officePid, out string host)
        {
            fgHwnd = NativeMethods.GetForegroundWindow();
            officePid = 0;
            host = "";
            if (fgHwnd == IntPtr.Zero) return false;
            NativeMethods.GetWindowThreadProcessId(fgHwnd, out officePid);
            if (officePid == 0) return false;
            host = GetOfficeHostByPid(officePid);
            return !string.IsNullOrEmpty(host);
        }

        private static bool IsLoopbackUrl(string url)
        {
            try
            {
                Uri uri = new Uri(url);
                return uri.IsLoopback;
            }
            catch
            {
                return false;
            }
        }

        private void ClearPendingGesture()
        {
            _gestureSettleTimer.Stop();
            _gestureExpireTimer.Stop();
            _pendingGestureTick = 0;
            _pendingGestureId = 0;
            _pendingProbeState = ProbeState.Idle;
            _pendingTrigger = GestureTrigger.Left;
        }

        private bool _lastWordVisualRectValid = false;
        private NativeMethods.RECT _lastWordVisualRect;
        private string _lastWordVisualSource = "";
        private uint _lastWordVisualPid = 0;

        private int _acrobatCaptureBusy = 0;

        private void StartPendingSelectionProbe(
            NativeMethods.POINT anchorPx,
            int minY,
            int maxY,
            uint officePid,
            IntPtr officeHwnd,
            string host,
            long tick,
            GestureTrigger trigger)
        {
            // Actively probe the matching Office add-in on mouse-up so we don't rely solely
            // on Office's throttled/occasionally dropped DocumentSelectionChanged event.
            long gestureId = ++_nextGestureId;
            _pendingGestureId = gestureId;
            _pendingGestureTick = tick;
            _pendingProbeState = ProbeState.InFlight;
            _pendingTrigger = trigger;
            _pendingAnchorPx = anchorPx;
            _pendingMinY = minY;
            _pendingMaxY = maxY;
            _pendingOfficePid = officePid;
            _pendingOfficeHwnd = officeHwnd;
            _pendingHost = host;

            _gestureSettleTimer.Stop();
            _gestureSettleTimer.Start();
            _gestureExpireTimer.Stop();
            _gestureExpireTimer.Start();

            IntPtr probeHwnd = officeHwnd;
            string probeHost = host;
            if (string.Equals(probeHost, "pdf", StringComparison.OrdinalIgnoreCase))
            {
                if (Interlocked.CompareExchange(ref _acrobatCaptureBusy, 1, 0) != 0)
                {
                    return;
                }
                Thread sta = new Thread(new ThreadStart(delegate
                {
                    try
                    {
                        CaptureAcrobatSelectionAndReport(probeHwnd, gestureId);
                    }
                    finally
                    {
                        Interlocked.Exchange(ref _acrobatCaptureBusy, 0);
                    }
                }));
                sta.SetApartmentState(ApartmentState.STA);
                sta.IsBackground = true;
                sta.Start();
                return;
            }
            ThreadPool.QueueUserWorkItem(delegate
            {
                SendSelectionProbe(probeHost, gestureId, probeHwnd);
            });
        }

        private static bool WaitModifiersReleased(int maxMs)
        {
            int waited = 0;
            while (waited < maxMs)
            {
                bool shiftDown = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_SHIFT) & 0x8000) != 0;
                bool altDown = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_MENU) & 0x8000) != 0;
                if (!shiftDown && !altDown) return true;
                Thread.Sleep(15);
                waited += 15;
            }
            return false;
        }

        private static void SendCtrlC()
        {
            NativeMethods.INPUT[] inputs = new NativeMethods.INPUT[4];
            int cb = Marshal.SizeOf(typeof(NativeMethods.INPUT));

            inputs[0].type = NativeMethods.INPUT_KEYBOARD;
            inputs[0].U.ki.wVk = NativeMethods.VK_CONTROL;

            inputs[1].type = NativeMethods.INPUT_KEYBOARD;
            inputs[1].U.ki.wVk = NativeMethods.VK_C;

            inputs[2].type = NativeMethods.INPUT_KEYBOARD;
            inputs[2].U.ki.wVk = NativeMethods.VK_C;
            inputs[2].U.ki.dwFlags = NativeMethods.KEYEVENTF_KEYUP;

            inputs[3].type = NativeMethods.INPUT_KEYBOARD;
            inputs[3].U.ki.wVk = NativeMethods.VK_CONTROL;
            inputs[3].U.ki.dwFlags = NativeMethods.KEYEVENTF_KEYUP;

            NativeMethods.SendInput((uint)inputs.Length, inputs, cb);
        }

        private static Dictionary<string, object> BackupClipboardFormats()
        {
            Dictionary<string, object> backup = new Dictionary<string, object>();
            try
            {
                System.Windows.Forms.IDataObject dataObj = System.Windows.Forms.Clipboard.GetDataObject();
                if (dataObj == null) return backup;
                string[] preferred = new string[]
                {
                    System.Windows.Forms.DataFormats.UnicodeText,
                    System.Windows.Forms.DataFormats.Text,
                    System.Windows.Forms.DataFormats.Html,
                    System.Windows.Forms.DataFormats.Rtf,
                    System.Windows.Forms.DataFormats.FileDrop,
                    System.Windows.Forms.DataFormats.Bitmap
                };
                for (int i = 0; i < preferred.Length; i++)
                {
                    string fmt = preferred[i];
                    try
                    {
                        if (dataObj.GetDataPresent(fmt, false))
                        {
                            object val = dataObj.GetData(fmt, false);
                            if (val != null) backup[fmt] = val;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            return backup;
        }

        private static void RestoreClipboardFormats(Dictionary<string, object> backup)
        {
            try
            {
                if (backup == null || backup.Count == 0)
                {
                    return;
                }
                System.Windows.Forms.DataObject restore = new System.Windows.Forms.DataObject();
                foreach (KeyValuePair<string, object> kv in backup)
                {
                    try { restore.SetData(kv.Key, false, kv.Value); } catch { }
                }
                System.Windows.Forms.Clipboard.SetDataObject(restore, true, 5, 15);
            }
            catch { }
        }

        private static string TryReadAcrobatSelectionViaUia(IntPtr acroHwnd)
        {
            try
            {
                if (acroHwnd == IntPtr.Zero) return "";
                AutomationElement root = AutomationElement.FromHandle(acroHwnd);
                if (root == null) return "";
                System.Windows.Automation.Condition cond = new PropertyCondition(AutomationElement.IsTextPatternAvailableProperty, true);
                AutomationElement el = root.FindFirst(TreeScope.Descendants, cond);
                if (el == null) return "";
                object pat;
                if (el.TryGetCurrentPattern(TextPattern.Pattern, out pat) && pat is TextPattern)
                {
                    System.Windows.Automation.Text.TextPatternRange[] ranges = ((TextPattern)pat).GetSelection();
                    if (ranges != null && ranges.Length > 0)
                    {
                        StringBuilder sb = new StringBuilder();
                        for (int i = 0; i < ranges.Length; i++)
                        {
                            string t = ranges[i].GetText(12000);
                            if (!string.IsNullOrWhiteSpace(t))
                            {
                                if (sb.Length > 0) sb.AppendLine();
                                sb.Append(t.Trim());
                            }
                        }
                        return sb.ToString();
                    }
                }
            }
            catch { }
            return "";
        }

        private string FetchAcrobatActivePage(IntPtr acroHwnd, out string fileName)
        {
            fileName = "";
            try
            {
                string url = _hubBaseUrl + "/api/pdf/active";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "GET";
                req.Timeout = 600;
                req.ReadWriteTimeout = 600;
                if (IsLoopbackUrl(url)) req.Proxy = null;
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream s = resp.GetResponseStream())
                using (StreamReader sr = new StreamReader(s, Encoding.UTF8))
                {
                    string txt = sr.ReadToEnd();
                    Dictionary<string, object> dict = _json.Deserialize<Dictionary<string, object>>(txt);
                    if (dict != null)
                    {
                        object v;
                        if (dict.TryGetValue("fileName", out v) && v != null) fileName = Convert.ToString(v);
                        if (dict.TryGetValue("currentPage", out v) && v != null)
                        {
                            int pg = Convert.ToInt32(v);
                            if (pg >= 1) return pg.ToString();
                        }
                    }
                }
            }
            catch { }
            if (string.IsNullOrEmpty(fileName) && acroHwnd != IntPtr.Zero)
            {
                string wt = NativeMethods.GetWindowTextStr(acroHwnd);
                int idx = wt.IndexOf(" - Adobe Acrobat", StringComparison.OrdinalIgnoreCase);
                fileName = idx > 0 ? wt.Substring(0, idx).Trim() : wt.Trim();
            }
            return "1";
        }

        private void PostPdfSelectionState(bool hasSelection, string source, string label, string text, long gestureId)
        {
            try
            {
                Dictionary<string, object> payload = new Dictionary<string, object>();
                payload["host"] = "pdf";
                payload["hasSelection"] = hasSelection;
                payload["gestureId"] = gestureId;
                payload["reason"] = "probe";
                if (hasSelection)
                {
                    payload["kind"] = "text";
                    payload["source"] = source;
                    payload["label"] = label;
                    payload["text"] = text.Length > 12000 ? text.Substring(0, 12000) : text;
                }
                byte[] bytes = Encoding.UTF8.GetBytes(_json.Serialize(payload));
                string url = _hubBaseUrl + "/api/selection";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.ContentLength = bytes.Length;
                req.Timeout = 1500;
                if (IsLoopbackUrl(url)) req.Proxy = null;
                using (Stream rs = req.GetRequestStream())
                {
                    rs.Write(bytes, 0, bytes.Length);
                }
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse()) { }
            }
            catch (Exception ex)
            {
                Logger.Error("PostPdfSelectionState failed: " + ex.Message);
            }
        }

        private void CaptureAcrobatSelectionAndReport(IntPtr acroHwnd, long gestureId)
        {
            if (_shuttingDown) return;
            Thread.Sleep(60);

            string captured = TryReadAcrobatSelectionViaUia(acroHwnd);
            if (string.IsNullOrWhiteSpace(captured))
            {
                IntPtr fg = NativeMethods.GetForegroundWindow();
                if (fg != IntPtr.Zero)
                {
                    uint fgPid;
                    NativeMethods.GetWindowThreadProcessId(fg, out fgPid);
                    if (!string.Equals(GetOfficeHostByPid(fgPid), "pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        Dispatcher.BeginInvoke(new Action(delegate
                        {
                            if (_pendingGestureId == gestureId) ClearPendingGesture();
                        }));
                        return;
                    }
                }

                Dictionary<string, object> backup = BackupClipboardFormats();
                bool hasBackup = backup.Count > 0;
                uint seqBefore = NativeMethods.GetClipboardSequenceNumber();
                WaitModifiersReleased(80);
                SendCtrlC();

                int waited = 0;
                bool changed = false;
                while (waited < 220)
                {
                    Thread.Sleep(15);
                    waited += 15;
                    if (NativeMethods.GetClipboardSequenceNumber() != seqBefore)
                    {
                        changed = true;
                        break;
                    }
                }

                if (changed)
                {
                    for (int retry = 0; retry < 4; retry++)
                    {
                        try
                        {
                            if (System.Windows.Forms.Clipboard.ContainsText(System.Windows.Forms.TextDataFormat.UnicodeText))
                            {
                                captured = System.Windows.Forms.Clipboard.GetText(System.Windows.Forms.TextDataFormat.UnicodeText);
                            }
                            break;
                        }
                        catch
                        {
                            Thread.Sleep(15);
                        }
                    }
                    if (hasBackup)
                    {
                        RestoreClipboardFormats(backup);
                    }
                    else
                    {
                        try { System.Windows.Forms.Clipboard.Clear(); } catch { }
                    }
                }
            }

            captured = (captured ?? "").Trim();
            if (string.IsNullOrEmpty(captured))
            {
                PostPdfSelectionState(false, "", "", "", gestureId);
                Dispatcher.BeginInvoke(new Action(delegate
                {
                    if (_pendingGestureId == gestureId) ClearPendingGesture();
                }));
                return;
            }

            string fileName;
            string pageStr = FetchAcrobatActivePage(acroHwnd, out fileName);
            string source = "pdf:page:" + pageStr;
            string label = "第 " + pageStr + " 页";
            PostPdfSelectionState(true, source, label, captured, gestureId);
        }

        private void HandleMouseEvent(int msg, NativeMethods.POINT pt, long tick)
        {
            if (IsPointInsideSelf(pt))
            {
                return;
            }

            if (msg == NativeMethods.WM_MOUSEWHEEL || msg == NativeMethods.WM_MOUSEHWHEEL)
            {
                _lastWordVisualRectValid = false;
                if (_isCompactShown || _pendingGestureTick != 0)
                {
                    HideBubble(false);
                }
                return;
            }

            if (msg == NativeMethods.WM_RBUTTONDOWN)
            {
                if (_isCompactShown || IsExpanded || _pendingGestureTick != 0)
                {
                    HideBubble(false);
                }

                _rightDownPt = pt;
                _rightDownInOfficeDoc = false;
                _rightDownOfficePid = 0;
                _rightDownOfficeRootHwnd = IntPtr.Zero;
                _rightDownHost = "";

                IntPtr rootHwnd;
                uint officePid;
                string host;
                if (TryGetOfficeWindowAtPoint(pt, out rootHwnd, out officePid, out host) &&
                    !string.Equals(host, "pdf", StringComparison.OrdinalIgnoreCase) &&
                    IsPointInsideOfficeDocumentArea(pt, officePid, rootHwnd))
                {
                    _rightDownInOfficeDoc = true;
                    _rightDownOfficePid = officePid;
                    _rightDownOfficeRootHwnd = rootHwnd;
                    _rightDownHost = host;
                }
                return;
            }

            if (msg == NativeMethods.WM_RBUTTONUP)
            {
                if (!_rightDownInOfficeDoc) return;
                uint expectedPid = _rightDownOfficePid;
                IntPtr expectedRoot = _rightDownOfficeRootHwnd;
                string expectedHost = _rightDownHost;
                _rightDownInOfficeDoc = false;
                _rightDownOfficePid = 0;
                _rightDownOfficeRootHwnd = IntPtr.Zero;
                _rightDownHost = "";

                IntPtr fgHwnd;
                uint officePid;
                string host;
                if (!TryGetForegroundOffice(out fgHwnd, out officePid, out host))
                {
                    if (expectedRoot == IntPtr.Zero || string.IsNullOrEmpty(expectedHost)) return;
                    fgHwnd = expectedRoot;
                    officePid = expectedPid;
                    host = expectedHost;
                }
                else if (expectedPid != 0 && officePid != expectedPid)
                {
                    return;
                }

                double scale = NativeMethods.GetScaleAtPoint(pt, fgHwnd);
                int maxRightClickMove = Math.Max(10, (int)Math.Round(8 * scale));
                if (Math.Abs(pt.X - _rightDownPt.X) > maxRightClickMove ||
                    Math.Abs(pt.Y - _rightDownPt.Y) > maxRightClickMove)
                {
                    return;
                }

                StartPendingSelectionProbe(pt, pt.Y, pt.Y, officePid, fgHwnd, host, tick, GestureTrigger.RightClick);
                return;
            }

            if (msg == NativeMethods.WM_LBUTTONDOWN)
            {
                if (IsExpanded || _isCompactShown || _pendingGestureTick != 0)
                {
                    HideBubble(false);
                }

                _rightDownInOfficeDoc = false;
                _rightDownHost = "";
                _mouseDownPt = pt;
                _mouseDownTick = tick;
                _mouseDownInOfficeDoc = false;
                _mouseDownOfficePid = 0;
                _mouseDownOfficeRootHwnd = IntPtr.Zero;
                _mouseDownHost = "";

                // Use WindowFromPoint (not GetForegroundWindow) because WH_MOUSE_LL fires
                // BEFORE Windows activates the clicked Office window when switching from another app
                // or from the expanded Ask/Comment bubble.
                IntPtr rootHwnd;
                uint officePid;
                string host;
                if (TryGetOfficeWindowAtPoint(pt, out rootHwnd, out officePid, out host) &&
                    !string.Equals(host, "pdf", StringComparison.OrdinalIgnoreCase) &&
                    IsPointInsideOfficeDocumentArea(pt, officePid, rootHwnd))
                {
                    _mouseDownInOfficeDoc = true;
                    _mouseDownOfficePid = officePid;
                    _mouseDownOfficeRootHwnd = rootHwnd;
                    _mouseDownHost = host;
                }
                return;
            }

            if (msg == NativeMethods.WM_LBUTTONUP)
            {
                if (!_mouseDownInOfficeDoc) return;
                uint expectedPid = _mouseDownOfficePid;
                IntPtr expectedRoot = _mouseDownOfficeRootHwnd;
                string expectedHost = _mouseDownHost;
                _mouseDownInOfficeDoc = false;
                _mouseDownOfficePid = 0;
                _mouseDownOfficeRootHwnd = IntPtr.Zero;
                _mouseDownHost = "";

                IntPtr fgHwnd;
                uint officePid;
                string host;
                if (!TryGetForegroundOffice(out fgHwnd, out officePid, out host))
                {
                    // Fallback: if mouse stayed inside the same Office window we clicked down on,
                    // allow foreground activation to settle momentarily rather than dropping the gesture.
                    if (expectedRoot == IntPtr.Zero || string.IsNullOrEmpty(expectedHost))
                    {
                        return;
                    }
                    fgHwnd = expectedRoot;
                    officePid = expectedPid;
                    host = expectedHost;
                }
                else if (expectedPid != 0 && officePid != expectedPid)
                {
                    return;
                }

                double scale = NativeMethods.GetScaleAtPoint(pt, fgHwnd);
                int dx = Math.Abs(pt.X - _mouseDownPt.X);
                int dy = Math.Abs(pt.Y - _mouseDownPt.Y);
                bool isDrag = (dx >= 6 || dy >= 6);

                uint dblMs = NativeMethods.GetDoubleClickTime();
                long sincePrevUp = tick - _prevMouseUpTick;
                int multiClickRadius = Math.Max(12, (int)Math.Round(10 * scale));
                bool isMultiClick = (_prevMouseUpTick > 0 && sincePrevUp >= 0 && sincePrevUp <= dblMs + 40 &&
                                     Math.Abs(pt.X - _prevMouseUpPt.X) <= multiClickRadius &&
                                     Math.Abs(pt.Y - _prevMouseUpPt.Y) <= multiClickRadius);

                bool isShiftClick = (NativeMethods.GetAsyncKeyState(NativeMethods.VK_SHIFT) & 0x8000) != 0;

                _prevMouseUpPt = pt;
                _prevMouseUpTick = tick;

                if (!isDrag && !isMultiClick && !isShiftClick)
                {
                    return;
                }

                StartPendingSelectionProbe(
                    pt,
                    Math.Min(_mouseDownPt.Y, pt.Y),
                    Math.Max(_mouseDownPt.Y, pt.Y),
                    officePid,
                    fgHwnd,
                    host,
                    tick,
                    GestureTrigger.Left
                );
            }
        }

        private void OnGestureSettleTick(object sender, EventArgs e)
        {
            _gestureSettleTimer.Stop();
            // Only use cached selection as a fallback when the probe endpoint failed (e.g. older Hub),
            // or for Word right-click when Word's modal context menu blocks Word.run() / COM beyond 240ms
            // while the pointer is clearly inside the already-selected visual object's cached bounds.
            if (_pendingProbeState == ProbeState.Failed)
            {
                TryShowFromPendingGesture(false);
                return;
            }
            if (_pendingTrigger == GestureTrigger.RightClick &&
                string.Equals(_pendingHost, "word", StringComparison.OrdinalIgnoreCase) &&
                _pendingGestureTick != 0 &&
                !IsExpanded)
            {
                SelectionState snap;
                lock (_selLock)
                {
                    snap = _latestSelection;
                }
                if (snap != null &&
                    snap.HasSelection &&
                    string.Equals(snap.Host, "word", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase) &&
                    _lastWordVisualRectValid &&
                    _lastWordVisualPid == _pendingOfficePid &&
                    string.Equals(_lastWordVisualSource, snap.Source ?? "", StringComparison.OrdinalIgnoreCase))
                {
                    double scale = NativeMethods.GetScaleAtPoint(_pendingAnchorPx, _pendingOfficeHwnd);
                    NativeMethods.RECT hit = _lastWordVisualRect.Inflate((int)Math.Round(16 * scale));
                    if (_pendingAnchorPx.X >= hit.Left && _pendingAnchorPx.X <= hit.Right &&
                        _pendingAnchorPx.Y >= hit.Top && _pendingAnchorPx.Y <= hit.Bottom)
                    {
                        Logger.Info(string.Format(
                            "Word right-click fallback using cached visual rect (gestureId={0}, source={1})",
                            _pendingGestureId, _lastWordVisualSource
                        ));
                        TryShowFromPendingGesture(true);
                    }
                }
            }
        }

        private void OnGestureExpireTick(object sender, EventArgs e)
        {
            _gestureExpireTimer.Stop();
            if (_pendingGestureTick == 0) return;

            if (_pendingTrigger != GestureTrigger.RightClick &&
                (_pendingProbeState == ProbeState.Probed || _pendingProbeState == ProbeState.Deferred || _pendingProbeState == ProbeState.InFlight))
            {
                Logger.Info(string.Format(
                    "Pending gesture expired without selection (host={0}, gestureId={1}, probeState={2})",
                    _pendingHost,
                    _pendingGestureId,
                    _pendingProbeState
                ));
            }
            else if (_pendingTrigger == GestureTrigger.RightClick &&
                     (_pendingProbeState == ProbeState.InFlight || _pendingProbeState == ProbeState.Failed))
            {
                Logger.Info(string.Format(
                    "Pending right-click expired (host={0}, gestureId={1}, probeState={2})",
                    _pendingHost,
                    _pendingGestureId,
                    _pendingProbeState
                ));
            }
            ClearPendingGesture();
        }

        private void TryShowFromPendingGesture(bool fromFreshSse)
        {
            if (_pendingGestureTick == 0 || IsExpanded) return;

            long elapsed = _clock.ElapsedMilliseconds - _pendingGestureTick;
            if (elapsed < 0 || elapsed > 2600)
            {
                if (fromFreshSse)
                {
                    Logger.Info(string.Format(
                        "Pending gesture elapsed out of window (host={0}, trigger={1}, elapsedMs={2}, gestureId={3})",
                        _pendingHost,
                        _pendingTrigger,
                        elapsed,
                        _pendingGestureId
                    ));
                }
                ClearPendingGesture();
                return;
            }

            SelectionState snap;
            lock (_selLock)
            {
                snap = _latestSelection;
            }

            if (snap == null || !snap.HasSelection) return;
            if (!string.Equals(snap.Host, _pendingHost, StringComparison.OrdinalIgnoreCase)) return;

            // Right-click trigger is strictly for PowerPoint visual objects (images, charts, graphics, groups, etc.)
            // so right-clicking ordinary text or empty canvas never clutters the native text context menu.
            if (_pendingTrigger == GestureTrigger.RightClick &&
                !string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase))
            {
                return;
            }

            IntPtr fgHwnd;
            uint fgPid;
            string fgHost;
            if (!TryGetForegroundOffice(out fgHwnd, out fgPid, out fgHost) || fgPid != _pendingOfficePid)
            {
                if (string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase))
                {
                    Logger.Info(string.Format(
                        "Visual gesture dropped on foreground mismatch (host={0}, fgHost={1}, pendingPid={2}, fgPid={3}, trigger={4})",
                        _pendingHost,
                        fgHost,
                        _pendingOfficePid,
                        fgPid,
                        _pendingTrigger
                    ));
                }
                ClearPendingGesture();
                return;
            }

            ShowCompactAt(_pendingAnchorPx, _pendingMinY, _pendingMaxY, _pendingOfficePid, _pendingOfficeHwnd, _pendingHost, _pendingTrigger, snap);
            if (fromFreshSse)
            {
                ClearPendingGesture();
            }
        }

        private static void ReleaseComObjectSafe(object obj)
        {
            if (obj == null) return;
            try
            {
                if (Marshal.IsComObject(obj))
                {
                    Marshal.FinalReleaseComObject(obj);
                }
            }
            catch
            {
                // ignore COM cleanup errors
            }
        }

        private static object GetComProp(object target, string propName)
        {
            return target.GetType().InvokeMember(
                propName,
                BindingFlags.GetProperty,
                null,
                target,
                null
            );
        }

        private static int ComPointsToScreenPx(object activeWindow, string methodName, double ptVal)
        {
            object res = activeWindow.GetType().InvokeMember(
                methodName,
                BindingFlags.InvokeMethod,
                null,
                activeWindow,
                new object[] { (float)ptVal }
            );
            return Convert.ToInt32(res);
        }

        private static bool IsValidShapeScreenRect(NativeMethods.RECT r, NativeMethods.POINT anchorPx, double scale)
        {
            if (r.Width < 8 || r.Height < 8 || r.Width > 12000 || r.Height > 12000)
            {
                return false;
            }
            NativeMethods.RECT hitBox = r.Inflate((int)Math.Round(72 * scale));
            return anchorPx.X >= hitBox.Left && anchorPx.X <= hitBox.Right &&
                   anchorPx.Y >= hitBox.Top && anchorPx.Y <= hitBox.Bottom;
        }

        private static int ComPointsToScreenPxInt(object activeWindow, string methodName, int ptVal)
        {
            object res = activeWindow.GetType().InvokeMember(
                methodName,
                BindingFlags.InvokeMethod,
                null,
                activeWindow,
                new object[] { ptVal }
            );
            return Convert.ToInt32(res);
        }

        private bool TryResolveVisualShapeRect(
            SelectionState snap,
            NativeMethods.POINT anchorPx,
            IntPtr officeHwnd,
            out NativeMethods.RECT rectOut)
        {
            rectOut = default(NativeMethods.RECT);
            if (snap == null || !string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            if (string.Equals(snap.Host, "powerpoint", StringComparison.OrdinalIgnoreCase))
            {
                return TryResolvePowerPointShapeRect(snap, anchorPx, officeHwnd, out rectOut);
            }
            if (string.Equals(snap.Host, "excel", StringComparison.OrdinalIgnoreCase))
            {
                return TryResolveExcelShapeRect(snap, anchorPx, officeHwnd, out rectOut);
            }
            if (string.Equals(snap.Host, "word", StringComparison.OrdinalIgnoreCase))
            {
                return TryResolveWordShapeRect(anchorPx, officeHwnd, out rectOut);
            }
            return false;
        }

        private bool TryResolveExcelShapeRect(
            SelectionState snap,
            NativeMethods.POINT anchorPx,
            IntPtr officeHwnd,
            out NativeMethods.RECT rectOut)
        {
            rectOut = default(NativeMethods.RECT);
            double scale = NativeMethods.GetScaleAtPoint(anchorPx, officeHwnd);
            object xlApp = null;
            object activeWin = null;
            object visRange = null;
            object sel = null;
            object shapeRange = null;
            object activeChart = null;
            object chartParent = null;
            try
            {
                xlApp = Marshal.GetActiveObject("Excel.Application");
                if (xlApp == null) return false;
                activeWin = GetComProp(xlApp, "ActiveWindow");
                if (activeWin == null) return false;

                double leftPt = 0, topPt = 0, widthPt = 0, heightPt = 0;
                bool hasPt = false;
                if (snap.HasBoundsPt && snap.BoundsWidthPt > 0 && snap.BoundsHeightPt > 0)
                {
                    leftPt = snap.BoundsLeftPt;
                    topPt = snap.BoundsTopPt;
                    widthPt = snap.BoundsWidthPt;
                    heightPt = snap.BoundsHeightPt;
                    hasPt = true;
                }
                else
                {
                    try
                    {
                        activeChart = GetComProp(xlApp, "ActiveChart");
                        if (activeChart != null)
                        {
                            chartParent = GetComProp(activeChart, "Parent");
                            leftPt = Convert.ToDouble(GetComProp(chartParent, "Left"));
                            topPt = Convert.ToDouble(GetComProp(chartParent, "Top"));
                            widthPt = Convert.ToDouble(GetComProp(chartParent, "Width"));
                            heightPt = Convert.ToDouble(GetComProp(chartParent, "Height"));
                            hasPt = widthPt > 0 && heightPt > 0;
                        }
                    }
                    catch { }

                    if (!hasPt)
                    {
                        sel = GetComProp(xlApp, "Selection");
                        if (sel != null)
                        {
                            try
                            {
                                shapeRange = GetComProp(sel, "ShapeRange");
                                if (shapeRange != null)
                                {
                                    leftPt = Convert.ToDouble(GetComProp(shapeRange, "Left"));
                                    topPt = Convert.ToDouble(GetComProp(shapeRange, "Top"));
                                    widthPt = Convert.ToDouble(GetComProp(shapeRange, "Width"));
                                    heightPt = Convert.ToDouble(GetComProp(shapeRange, "Height"));
                                    hasPt = widthPt > 0 && heightPt > 0;
                                }
                            }
                            catch { }
                        }
                    }
                }

                if (!hasPt) return false;

                double zoom = 1.0;
                try { zoom = Math.Max(0.1, Convert.ToDouble(GetComProp(activeWin, "Zoom")) / 100.0); } catch { }
                double visLeftPt = 0, visTopPt = 0;
                visRange = GetComProp(activeWin, "VisibleRange");
                if (visRange != null)
                {
                    visLeftPt = Convert.ToDouble(GetComProp(visRange, "Left"));
                    visTopPt = Convert.ToDouble(GetComProp(visRange, "Top"));
                }

                int originX = ComPointsToScreenPxInt(activeWin, "PointsToScreenPixelsX", 0);
                int originY = ComPointsToScreenPxInt(activeWin, "PointsToScreenPixelsY", 0);
                // Excel's PointsToScreenPixelsX/Y returns true physical screen pixels for the grid
                // origin (0, 0), whereas non-zero arguments add raw 1:1 unscaled increments
                // (e.g. X(100) - X(0) == 100 regardless of DPI/zoom). Convert points -> px via DPI.
                double pxPerPt = (96.0 / 72.0) * scale;

                NativeMethods.RECT r;
                r.Left = (int)Math.Round(originX + (leftPt - visLeftPt) * zoom * pxPerPt);
                r.Top = (int)Math.Round(originY + (topPt - visTopPt) * zoom * pxPerPt);
                r.Right = (int)Math.Round(originX + (leftPt + widthPt - visLeftPt) * zoom * pxPerPt);
                r.Bottom = (int)Math.Round(originY + (topPt + heightPt - visTopPt) * zoom * pxPerPt);
                if (r.Left > r.Right) { int tmp = r.Left; r.Left = r.Right; r.Right = tmp; }
                if (r.Top > r.Bottom) { int tmp = r.Top; r.Top = r.Bottom; r.Bottom = tmp; }

                if (IsValidShapeScreenRect(r, anchorPx, scale))
                {
                    rectOut = r;
                    return true;
                }
                Logger.Info(string.Format(
                    "TryResolveExcelShapeRect invalid rect=({0},{1})-({2},{3}) anchor=({4},{5}) scale={6:F2}",
                    r.Left, r.Top, r.Right, r.Bottom, anchorPx.X, anchorPx.Y, scale
                ));
            }
            catch (Exception ex)
            {
                Logger.Info("TryResolveExcelShapeRect skipped: " + ex.Message);
            }
            finally
            {
                ReleaseComObjectSafe(chartParent);
                ReleaseComObjectSafe(activeChart);
                ReleaseComObjectSafe(shapeRange);
                ReleaseComObjectSafe(sel);
                ReleaseComObjectSafe(visRange);
                ReleaseComObjectSafe(activeWin);
                ReleaseComObjectSafe(xlApp);
            }
            return false;
        }

        private bool TryResolveWordShapeRect(
            NativeMethods.POINT anchorPx,
            IntPtr officeHwnd,
            out NativeMethods.RECT rectOut)
        {
            rectOut = default(NativeMethods.RECT);
            double scale = NativeMethods.GetScaleAtPoint(anchorPx, officeHwnd);
            object wordApp = null;
            object activeWin = null;
            object sel = null;
            object shapeRange = null;
            object inlineShapes = null;
            object targetObj = null;
            object targetRange = null;
            try
            {
                wordApp = Marshal.GetActiveObject("Word.Application");
                if (wordApp == null) return false;
                activeWin = GetComProp(wordApp, "ActiveWindow");
                if (activeWin == null) return false;
                sel = GetComProp(activeWin, "Selection");
                if (sel == null) return false;

                try
                {
                    shapeRange = GetComProp(sel, "ShapeRange");
                    if (shapeRange != null && Convert.ToInt32(GetComProp(shapeRange, "Count")) > 0)
                    {
                        targetObj = shapeRange.GetType().InvokeMember("Item", BindingFlags.InvokeMethod, null, shapeRange, new object[] { 1 });
                    }
                }
                catch { }

                if (targetObj == null)
                {
                    try
                    {
                        inlineShapes = GetComProp(sel, "InlineShapes");
                        if (inlineShapes != null && Convert.ToInt32(GetComProp(inlineShapes, "Count")) > 0)
                        {
                            targetObj = inlineShapes.GetType().InvokeMember("Item", BindingFlags.InvokeMethod, null, inlineShapes, new object[] { 1 });
                            targetRange = GetComProp(targetObj, "Range");
                        }
                    }
                    catch { }
                }

                object pointTarget = targetRange ?? targetObj;
                if (pointTarget == null) return false;

                object[] args = new object[] { 0, 0, 0, 0, pointTarget };
                ParameterModifier pm = new ParameterModifier(5);
                pm[0] = true;
                pm[1] = true;
                pm[2] = true;
                pm[3] = true;
                pm[4] = false;
                activeWin.GetType().InvokeMember(
                    "GetPoint",
                    BindingFlags.InvokeMethod,
                    null,
                    activeWin,
                    args,
                    new ParameterModifier[] { pm },
                    null,
                    null
                );

                int l = Convert.ToInt32(args[0]);
                int t = Convert.ToInt32(args[1]);
                int w = Convert.ToInt32(args[2]);
                int h = Convert.ToInt32(args[3]);
                NativeMethods.RECT r;
                r.Left = l;
                r.Top = t;
                r.Right = l + w;
                r.Bottom = t + h;
                if (IsValidShapeScreenRect(r, anchorPx, scale))
                {
                    rectOut = r;
                    return true;
                }
                Logger.Info(string.Format(
                    "TryResolveWordShapeRect invalid rect=({0},{1})-({2},{3}) anchor=({4},{5}) scale={6:F2}",
                    r.Left, r.Top, r.Right, r.Bottom, anchorPx.X, anchorPx.Y, scale
                ));
            }
            catch (Exception ex)
            {
                Logger.Info("TryResolveWordShapeRect skipped: " + ex.Message);
            }
            finally
            {
                ReleaseComObjectSafe(targetRange);
                ReleaseComObjectSafe(targetObj);
                ReleaseComObjectSafe(inlineShapes);
                ReleaseComObjectSafe(shapeRange);
                ReleaseComObjectSafe(sel);
                ReleaseComObjectSafe(activeWin);
                ReleaseComObjectSafe(wordApp);
            }
            return false;
        }

        private bool TryResolvePowerPointShapeRect(
            SelectionState snap,
            NativeMethods.POINT anchorPx,
            IntPtr officeHwnd,
            out NativeMethods.RECT rectOut)
        {
            rectOut = default(NativeMethods.RECT);
            if (snap == null ||
                !string.Equals(snap.Host, "powerpoint", StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            double scale = NativeMethods.GetScaleAtPoint(anchorPx, officeHwnd);
            object pptApp = null;
            object activeWin = null;
            object selection = null;
            object shapeRange = null;
            try
            {
                pptApp = Marshal.GetActiveObject("PowerPoint.Application");
                if (pptApp == null) return false;
                activeWin = GetComProp(pptApp, "ActiveWindow");
                if (activeWin == null) return false;

                // 1. Prefer exact union bounds reported by PowerPoint.js (handles multi-selection too)
                if (snap.HasBoundsPt && snap.BoundsWidthPt > 0 && snap.BoundsHeightPt > 0)
                {
                    NativeMethods.RECT r;
                    r.Left = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsX", snap.BoundsLeftPt);
                    r.Top = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsY", snap.BoundsTopPt);
                    r.Right = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsX", snap.BoundsLeftPt + snap.BoundsWidthPt);
                    r.Bottom = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsY", snap.BoundsTopPt + snap.BoundsHeightPt);
                    if (r.Left > r.Right) { int tmp = r.Left; r.Left = r.Right; r.Right = tmp; }
                    if (r.Top > r.Bottom) { int tmp = r.Top; r.Top = r.Bottom; r.Bottom = tmp; }
                    if (IsValidShapeScreenRect(r, anchorPx, scale))
                    {
                        rectOut = r;
                        return true;
                    }
                }

                // 2. Fallback to COM Selection.ShapeRange (works for nested grouped shapes or older taskpanes)
                selection = GetComProp(activeWin, "Selection");
                if (selection == null) return false;
                int selType = Convert.ToInt32(GetComProp(selection, "Type"));
                if (selType == 2) // ppSelectionShapes
                {
                    shapeRange = GetComProp(selection, "ShapeRange");
                    if (shapeRange != null)
                    {
                        double l = Convert.ToDouble(GetComProp(shapeRange, "Left"));
                        double t = Convert.ToDouble(GetComProp(shapeRange, "Top"));
                        double w = Convert.ToDouble(GetComProp(shapeRange, "Width"));
                        double h = Convert.ToDouble(GetComProp(shapeRange, "Height"));
                        if (w > 0 && h > 0)
                        {
                            NativeMethods.RECT r;
                            r.Left = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsX", l);
                            r.Top = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsY", t);
                            r.Right = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsX", l + w);
                            r.Bottom = ComPointsToScreenPx(activeWin, "PointsToScreenPixelsY", t + h);
                            if (r.Left > r.Right) { int tmp = r.Left; r.Left = r.Right; r.Right = tmp; }
                            if (r.Top > r.Bottom) { int tmp = r.Top; r.Top = r.Bottom; r.Bottom = tmp; }
                            if (IsValidShapeScreenRect(r, anchorPx, scale))
                            {
                                rectOut = r;
                                return true;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Logger.Info("TryResolvePowerPointShapeRect skipped: " + ex.Message);
            }
            finally
            {
                ReleaseComObjectSafe(shapeRange);
                ReleaseComObjectSafe(selection);
                ReleaseComObjectSafe(activeWin);
                ReleaseComObjectSafe(pptApp);
            }
            return false;
        }

        private void SetNoActivateStyle(bool noActivate)
        {
            if (_hwnd == IntPtr.Zero) return;
            int ex = NativeMethods.GetWindowLong(_hwnd, NativeMethods.GWL_EXSTYLE);
            int nextEx = noActivate
                ? (ex | NativeMethods.WS_EX_NOACTIVATE)
                : (ex & ~NativeMethods.WS_EX_NOACTIVATE);
            if (nextEx != ex)
            {
                NativeMethods.SetWindowLong(_hwnd, NativeMethods.GWL_EXSTYLE, nextEx);
            }
        }

        private void ShowCompactAt(NativeMethods.POINT anchorPx, int minY, int maxY, uint officePid, IntPtr officeHwnd, string host, GestureTrigger trigger, SelectionState snap)
        {
            _shownAnchorPx = anchorPx;
            _shownMinY = minY;
            _shownMaxY = maxY;
            _shownOfficePid = officePid;
            _shownOfficeHwnd = officeHwnd;
            _shownHost = host;
            _shownTrigger = trigger;
            NativeMethods.RECT resolvedRect;
            _shownShapeRectValid = TryResolveVisualShapeRect(snap, anchorPx, officeHwnd, out resolvedRect);
            if (!_shownShapeRectValid &&
                string.Equals(host, "word", StringComparison.OrdinalIgnoreCase) &&
                snap != null &&
                string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase) &&
                _lastWordVisualRectValid &&
                _lastWordVisualPid == officePid &&
                string.Equals(_lastWordVisualSource, snap.Source ?? "", StringComparison.OrdinalIgnoreCase))
            {
                double scale = NativeMethods.GetScaleAtPoint(anchorPx, officeHwnd);
                if (IsValidShapeScreenRect(_lastWordVisualRect, anchorPx, scale))
                {
                    resolvedRect = _lastWordVisualRect;
                    _shownShapeRectValid = true;
                }
            }
            else if (_shownShapeRectValid &&
                     string.Equals(host, "word", StringComparison.OrdinalIgnoreCase) &&
                     snap != null &&
                     string.Equals(snap.Kind, "visual", StringComparison.OrdinalIgnoreCase))
            {
                _lastWordVisualRectValid = true;
                _lastWordVisualRect = resolvedRect;
                _lastWordVisualSource = snap.Source ?? "";
                _lastWordVisualPid = officePid;
            }
            _shownShapeRect = resolvedRect;
            _isCompactShown = true;
            _expandedMode = ExpandedMode.None;
            _expandedSelection = null;

            _changingWindowMode = true;
            try
            {
                SetNoActivateStyle(true);
                _compactPanel.Visibility = Visibility.Visible;
                _askPanel.Visibility = Visibility.Collapsed;
                _commentPanel.Visibility = Visibility.Collapsed;

                if (!IsVisible)
                {
                    Opacity = 0;
                    Show();
                }
                UpdateLayout();
                PositionSmart(false, _shownShapeRectValid || trigger == GestureTrigger.RightClick);
                Opacity = 1;
            }
            finally
            {
                _changingWindowMode = false;
            }

            _antiOverlapAttempts = 0;
            _antiOverlapTimer.Stop();
            _antiOverlapTimer.Start();
            _watchTimer.Start();
        }

        private static SelectionState CloneSelection(SelectionState src)
        {
            if (src == null) return null;
            SelectionState copy = new SelectionState();
            copy.Host = src.Host;
            copy.HasSelection = src.HasSelection;
            copy.Source = src.Source;
            copy.Label = src.Label;
            copy.Text = src.Text;
            copy.Kind = src.Kind;
            copy.HasBoundsPt = src.HasBoundsPt;
            copy.BoundsLeftPt = src.BoundsLeftPt;
            copy.BoundsTopPt = src.BoundsTopPt;
            copy.BoundsWidthPt = src.BoundsWidthPt;
            copy.BoundsHeightPt = src.BoundsHeightPt;
            copy.UpdatedAt = src.UpdatedAt;
            return copy;
        }

        private void HandleExpandAskClick()
        {
            if (!_isCompactShown && !IsExpanded) return;

            SelectionState snap;
            lock (_selLock)
            {
                snap = CloneSelection(_latestSelection);
            }

            _askHost = _shownHost;
            _askOfficeHwnd = _shownOfficeHwnd;
            _expandedSelection = snap;

            _askInputBox.Text = "";

            _antiOverlapTimer.Stop();
            _isCompactShown = false;
            _expandedMode = ExpandedMode.Ask;
            ClearPendingGesture();

            _changingWindowMode = true;
            try
            {
                _compactPanel.Visibility = Visibility.Collapsed;
                _commentPanel.Visibility = Visibility.Collapsed;
                _askPanel.Visibility = Visibility.Visible;
                SetNoActivateStyle(false);

                UpdateLayout();
                PositionSmart(true);
                Opacity = 1;

                NativeMethods.SetForegroundWindow(_hwnd);
                Activate();
                _askInputBox.Focus();
                Keyboard.Focus(_askInputBox);
            }
            finally
            {
                _changingWindowMode = false;
            }

            _watchTimer.Start();
        }

        private void HandleExpandCommentClick()
        {
            if (!_isCompactShown && !IsExpanded) return;

            SelectionState snap;
            lock (_selLock)
            {
                snap = CloneSelection(_latestSelection);
            }

            _askHost = _shownHost;
            _askOfficeHwnd = _shownOfficeHwnd;
            _expandedSelection = snap;

            _commentInputBox.Text = "";
            _commentPlaceholder.Visibility = Visibility.Visible;

            _antiOverlapTimer.Stop();
            _isCompactShown = false;
            _expandedMode = ExpandedMode.Comment;
            ClearPendingGesture();

            _changingWindowMode = true;
            try
            {
                _compactPanel.Visibility = Visibility.Collapsed;
                _askPanel.Visibility = Visibility.Collapsed;
                _commentPanel.Visibility = Visibility.Visible;
                SetNoActivateStyle(false);

                UpdateLayout();
                PositionSmart(true);
                Opacity = 1;

                NativeMethods.SetForegroundWindow(_hwnd);
                Activate();
                _commentInputBox.Focus();
                Keyboard.Focus(_commentInputBox);
            }
            finally
            {
                _changingWindowMode = false;
            }

            _watchTimer.Start();
        }

        private void OnWindowSizeChanged(object sender, SizeChangedEventArgs e)
        {
            if (_changingWindowMode || !IsExpanded || !IsVisible || _hwnd == IntPtr.Zero) return;
            if (!e.HeightChanged) return;
            NativeMethods.RECT curRect;
            if (!NativeMethods.GetWindowRect(_hwnd, out curRect)) return;

            NativeMethods.POINT pt;
            pt.X = curRect.Left + curRect.Width / 2;
            pt.Y = curRect.Top + curRect.Height / 2;
            double scale = NativeMethods.GetScaleAtPoint(pt, _askOfficeHwnd);
            int marginPx = (int)Math.Round(SHADOW_MARGIN_DIP * scale);
            int edgePad = (int)Math.Round(8 * scale);

            IntPtr hMon = NativeMethods.MonitorFromPoint(pt, NativeMethods.MONITOR_DEFAULTTONEAREST);
            NativeMethods.MONITORINFO mi = new NativeMethods.MONITORINFO();
            mi.cbSize = Marshal.SizeOf(typeof(NativeMethods.MONITORINFO));
            if (hMon == IntPtr.Zero || !NativeMethods.GetMonitorInfo(hMon, ref mi)) return;

            int visBottom = curRect.Bottom - marginPx;
            int maxBottom = mi.rcWork.Bottom - edgePad;
            if (visBottom > maxBottom)
            {
                int shift = visBottom - maxBottom;
                int newY = Math.Max(mi.rcWork.Top + edgePad - marginPx, curRect.Top - shift);
                NativeMethods.SetWindowPos(
                    _hwnd,
                    NativeMethods.HWND_TOPMOST,
                    curRect.Left,
                    newY,
                    0,
                    0,
                    NativeMethods.SWP_NOSIZE | NativeMethods.SWP_NOACTIVATE
                );
            }
        }

        private void OnAskInputPreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                e.Handled = true;
                HideBubble(true);
                return;
            }
            if (e.Key == Key.Enter &&
                (Keyboard.Modifiers == ModifierKeys.None || Keyboard.Modifiers == ModifierKeys.Control))
            {
                e.Handled = true;
                SubmitAskPrompt(_askInputBox.Text);
            }
        }

        private void OnCommentInputPreviewKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape)
            {
                e.Handled = true;
                HideBubble(true);
                return;
            }
            if (e.Key == Key.Enter &&
                (Keyboard.Modifiers == ModifierKeys.None || Keyboard.Modifiers == ModifierKeys.Control))
            {
                e.Handled = true;
                SubmitComment(_commentInputBox.Text);
            }
        }

        private void HandleQuoteClick()
        {
            string host = _shownHost;
            uint officePid = _shownOfficePid;
            IntPtr officeHwnd = _shownOfficeHwnd;
            GestureTrigger trigger = _shownTrigger;
            SelectionState snap;
            lock (_selLock)
            {
                snap = CloneSelection(_latestSelection);
            }
            HideBubble(false);

            ThreadPool.QueueUserWorkItem(delegate
            {
                if (trigger == GestureTrigger.RightClick)
                {
                    DismissOfficeContextMenus(officePid, officeHwnd);
                    Thread.Sleep(25);
                }
                PostBubbleAction("quote", host, null, snap);
                Thread.Sleep(50);
                if (string.Equals(host, "pdf", StringComparison.OrdinalIgnoreCase))
                {
                    TryFocusPdfSidebar();
                }
                else
                {
                    TryFocusTaskpaneWebView(officeHwnd, false);
                }
            });
        }

        private void SubmitAskPrompt(string rawPrompt)
        {
            string prompt = rawPrompt == null ? "" : rawPrompt.Trim();
            if (string.IsNullOrEmpty(prompt))
            {
                return;
            }

            string host = _askHost;
            SelectionState snap = _expandedSelection;
            HideBubble(true);

            ThreadPool.QueueUserWorkItem(delegate
            {
                PostBubbleAction("ask", host, prompt, snap);
            });
        }

        private void SubmitComment(string rawComment)
        {
            string comment = rawComment == null ? "" : rawComment.Trim();
            if (string.IsNullOrEmpty(comment))
            {
                return;
            }

            string host = _askHost;
            SelectionState snap = _expandedSelection;
            HideBubble(true);

            ThreadPool.QueueUserWorkItem(delegate
            {
                PostBubbleAction("comment", host, comment, snap);
            });
        }

        private void HideBubble(bool restoreOfficeFocus)
        {
            HideBubble(restoreOfficeFocus, false);
        }

        private void HideBubble(bool restoreOfficeFocus, bool keepPendingGesture)
        {
            _antiOverlapTimer.Stop();
            _watchTimer.Stop();
            if (!keepPendingGesture)
            {
                ClearPendingGesture();
            }

            IntPtr restoreHwnd = restoreOfficeFocus ? _askOfficeHwnd : IntPtr.Zero;
            _isCompactShown = false;
            _expandedMode = ExpandedMode.None;
            _expandedSelection = null;
            _shownShapeRectValid = false;

            _changingWindowMode = true;
            try
            {
                SetNoActivateStyle(true);
                Hide();
                if (restoreHwnd != IntPtr.Zero)
                {
                    NativeMethods.SetForegroundWindow(restoreHwnd);
                }
            }
            catch
            {
                // ignore
            }
            finally
            {
                _changingWindowMode = false;
            }
        }

        private void OnWindowDeactivated(object sender, EventArgs e)
        {
            if (_changingWindowMode) return;
            if (IsExpanded)
            {
                HideBubble(false);
            }
        }

        private void OnAntiOverlapTick(object sender, EventArgs e)
        {
            if (!_isCompactShown)
            {
                _antiOverlapTimer.Stop();
                return;
            }
            _antiOverlapAttempts++;
            PositionSmart(false);
            if (_antiOverlapAttempts >= 6)
            {
                _antiOverlapTimer.Stop();
            }
        }

        private void OnWatchTick(object sender, EventArgs e)
        {
            if (!_isCompactShown && !IsExpanded)
            {
                _watchTimer.Stop();
                return;
            }

            // Escape closes bubble cleanly without needing a global keyboard hook
            if ((NativeMethods.GetAsyncKeyState(NativeMethods.VK_ESCAPE) & 0x8000) != 0)
            {
                HideBubble(IsExpanded);
                return;
            }

            IntPtr fg = NativeMethods.GetForegroundWindow();
            if (IsExpanded)
            {
                if (fg != _hwnd && fg != _askOfficeHwnd)
                {
                    HideBubble(false);
                }
            }
            else if (_isCompactShown)
            {
                uint fgPid;
                NativeMethods.GetWindowThreadProcessId(fg, out fgPid);
                if (fgPid != _shownOfficePid)
                {
                    HideBubble(false);
                }
            }
        }

        private void PositionSmart(bool forceActivate)
        {
            PositionSmart(forceActivate, false);
        }

        private void PositionSmart(bool forceActivate, bool logPlacement)
        {
            if (_hwnd == IntPtr.Zero) return;

            double scale = NativeMethods.GetScaleAtPoint(_shownAnchorPx, _shownOfficeHwnd);
            double fallbackW = _expandedMode == ExpandedMode.Comment ? 356 : (_expandedMode == ExpandedMode.Ask ? 346 : 210);
            double fallbackH = _expandedMode == ExpandedMode.Comment ? 148 : (_expandedMode == ExpandedMode.Ask ? 132 : 52);
            double actualWinW = ActualWidth > 0 ? ActualWidth : fallbackW;
            double actualWinH = ActualHeight > 0 ? ActualHeight : fallbackH;

            int marginPx = (int)Math.Round(SHADOW_MARGIN_DIP * scale);
            int winWPx = (int)Math.Round(actualWinW * scale);
            int winHPx = (int)Math.Round(actualWinH * scale);
            int visW = Math.Max(40, winWPx - marginPx * 2);
            int visH = Math.Max(24, winHPx - marginPx * 2);

            IntPtr hMon = NativeMethods.MonitorFromPoint(_shownAnchorPx, NativeMethods.MONITOR_DEFAULTTONEAREST);
            NativeMethods.MONITORINFO mi = new NativeMethods.MONITORINFO();
            mi.cbSize = Marshal.SizeOf(typeof(NativeMethods.MONITORINFO));
            NativeMethods.RECT work;
            if (hMon != IntPtr.Zero && NativeMethods.GetMonitorInfo(hMon, ref mi))
            {
                work = mi.rcWork;
            }
            else
            {
                work.Left = 0;
                work.Top = 0;
                work.Right = (int)Math.Round(SystemParameters.PrimaryScreenWidth * scale);
                work.Bottom = (int)Math.Round(SystemParameters.PrimaryScreenHeight * scale);
            }

            int gap = (int)Math.Round(10 * scale);
            int belowOffset = (int)Math.Round(24 * scale);
            int aboveOffset = (int)Math.Round(20 * scale);
            int edgePad = (int)Math.Round(8 * scale);

            // Clamp within the active Office document viewport (excluding Title Bar, Ribbon,
            // Rulers, Navigation Pane, Taskpane, Scrollbars, and Status Bar) when resolvable.
            NativeMethods.RECT bounds = GetOfficeDocumentViewportRect(
                _shownHost,
                _shownOfficeHwnd,
                _shownAnchorPx,
                work,
                visW,
                visH,
                edgePad
            );

            int baseX = _shownAnchorPx.X - Math.Min(visW / 3, (int)Math.Round(56 * scale));
            int baselineBottom = Math.Max(_shownAnchorPx.Y, _shownMaxY);
            int baselineTop = Math.Min(_shownAnchorPx.Y, _shownMinY);

            List<NativeMethods.RECT> popups = GetOfficePopupRects(_shownOfficePid, _shownOfficeHwnd, scale, gap);

            List<NativeMethods.RECT> candidates = new List<NativeMethods.RECT>();
            NativeMethods.RECT shapeAvoidRect = default(NativeMethods.RECT);
            bool avoidShape = false;
            bool isRightClickCompact = (_shownTrigger == GestureTrigger.RightClick && !forceActivate);
            string placementMode = "anchor";

            if (_shownShapeRectValid)
            {
                int belowShapeGap = (int)Math.Round(12 * scale);
                int sideShapeGap = (int)Math.Round(12 * scale);
                int topShapeGap = (int)Math.Round(28 * scale); // clears rotation handle
                shapeAvoidRect = _shownShapeRect.Inflate((int)Math.Round(6 * scale));
                avoidShape = true;

                NativeMethods.RECT visShape = NativeMethods.RECT.Intersect(_shownShapeRect, bounds);
                bool hasVisShape = visShape.Width > 0 && visShape.Height > 0;
                bool shapeClippedTop = _shownShapeRect.Top < bounds.Top;
                bool shapeClippedBottom = _shownShapeRect.Bottom > bounds.Bottom;
                bool shapeClippedVert = shapeClippedTop || shapeClippedBottom;
                bool shapeFillsHeight = hasVisShape && visShape.Height >= (int)Math.Round(bounds.Height * 0.72);

                int sideCursorY = _shownAnchorPx.Y - visH / 2;
                int sideCenterY = hasVisShape
                    ? visShape.Top + Math.Max(0, (visShape.Height - visH) / 2)
                    : sideCursorY;

                if (shapeClippedVert || (isRightClickCompact && shapeFillsHeight))
                {
                    placementMode = "shape-oversized";
                    // For tall or viewport-clipped visual objects, prefer blank margin beside the
                    // object aligned with the cursor (only if reasonably close to the click), and
                    // unclipped top/bottom edges only if close to the click. Otherwise fall back to
                    // near-cursor positioning inside the document viewport.
                    int maxSideDistPx = (int)Math.Round(300 * scale);
                    int maxVertDistPx = (int)Math.Round(260 * scale);
                    if ((_shownAnchorPx.X - _shownShapeRect.Left) <= maxSideDistPx)
                    {
                        candidates.Add(MakeClampedRect(_shownShapeRect.Left - visW - sideShapeGap, sideCursorY, visW, visH, bounds, edgePad));
                    }
                    if ((_shownShapeRect.Right - _shownAnchorPx.X) <= maxSideDistPx)
                    {
                        candidates.Add(MakeClampedRect(_shownShapeRect.Right + sideShapeGap, sideCursorY, visW, visH, bounds, edgePad));
                    }
                    if (!shapeClippedBottom && (_shownShapeRect.Bottom - _shownAnchorPx.Y) <= maxVertDistPx)
                    {
                        candidates.Add(MakeClampedRect(_shownShapeRect.Left, _shownShapeRect.Bottom + belowShapeGap, visW, visH, bounds, edgePad));
                        candidates.Add(MakeClampedRect(_shownShapeRect.Right - visW, _shownShapeRect.Bottom + belowShapeGap, visW, visH, bounds, edgePad));
                    }
                    if (!shapeClippedTop && (_shownAnchorPx.Y - _shownShapeRect.Top) <= maxVertDistPx)
                    {
                        candidates.Add(MakeClampedRect(_shownShapeRect.Left, _shownShapeRect.Top - visH - topShapeGap, visW, visH, bounds, edgePad));
                        candidates.Add(MakeClampedRect(_shownShapeRect.Right - visW, _shownShapeRect.Top - visH - topShapeGap, visW, visH, bounds, edgePad));
                    }
                }
                else
                {
                    placementMode = "shape-outside";
                    // For visual objects that fit inside the document viewport, keep the bubble
                    // outside the image bounding box — defaulting to below its bottom-left edge.
                    int sideY = isRightClickCompact ? sideCursorY : (_shownShapeRect.Bottom - visH);
                    // 1. Default: outside bottom-left of image
                    candidates.Add(MakeClampedRect(_shownShapeRect.Left, _shownShapeRect.Bottom + belowShapeGap, visW, visH, bounds, edgePad));
                    // 2. Outside bottom-right of image (if context menu occupies bottom-left)
                    candidates.Add(MakeClampedRect(_shownShapeRect.Right - visW, _shownShapeRect.Bottom + belowShapeGap, visW, visH, bounds, edgePad));
                    // 3. Outside left side
                    candidates.Add(MakeClampedRect(_shownShapeRect.Left - visW - sideShapeGap, sideY, visW, visH, bounds, edgePad));
                    // 4. Outside left side, vertically centered in visible portion
                    candidates.Add(MakeClampedRect(_shownShapeRect.Left - visW - sideShapeGap, sideCenterY, visW, visH, bounds, edgePad));
                    // 5. Outside top-left of image (above rotation handle, strictly inside viewport)
                    candidates.Add(MakeClampedRect(_shownShapeRect.Left, _shownShapeRect.Top - visH - topShapeGap, visW, visH, bounds, edgePad));
                    // 6. Outside right side
                    candidates.Add(MakeClampedRect(_shownShapeRect.Right + sideShapeGap, sideY, visW, visH, bounds, edgePad));
                    // 7. Outside top-right of image
                    candidates.Add(MakeClampedRect(_shownShapeRect.Right - visW, _shownShapeRect.Top - visH - topShapeGap, visW, visH, bounds, edgePad));
                }
            }
            else if (isRightClickCompact)
            {
                placementMode = "right-click";
                AppendRightClickCandidates(candidates, _shownAnchorPx, popups, bounds, visW, visH, edgePad, scale);
            }
            else
            {
                placementMode = "anchor";
                AppendAnchorCandidates(candidates, _shownAnchorPx, baseX, baselineTop, baselineBottom, popups, bounds, visW, visH, edgePad, belowOffset, aboveOffset, scale);
            }

            NativeMethods.RECT chosen;
            long bestScore = long.MaxValue;
            long chosenPopupOverlap = long.MaxValue;
            if (candidates.Count > 0)
            {
                TryScoreCandidates(candidates, popups, avoidShape, shapeAvoidRect, out chosen, out bestScore, out chosenPopupOverlap);
            }
            else
            {
                chosen = MakeClampedRect(baseX, baselineBottom + belowOffset, visW, visH, bounds, edgePad);
            }

            // If no outside-image candidate fits cleanly inside the document viewport without
            // overlapping the image or native popups, fall back to near-cursor positioning inside
            // the viewport rather than jamming the bubble into a distant corner or the Ribbon.
            if (_shownShapeRectValid && bestScore > 0)
            {
                List<NativeMethods.RECT> fallbackCandidates = new List<NativeMethods.RECT>();
                if (isRightClickCompact)
                {
                    AppendRightClickCandidates(fallbackCandidates, _shownAnchorPx, popups, bounds, visW, visH, edgePad, scale);
                }
                else
                {
                    AppendAnchorCandidates(fallbackCandidates, _shownAnchorPx, baseX, baselineTop, baselineBottom, popups, bounds, visW, visH, edgePad, belowOffset, aboveOffset, scale);
                }
                if (fallbackCandidates.Count > 0)
                {
                    NativeMethods.RECT fbChosen;
                    long fbBestScore;
                    long fbPopupOverlap;
                    TryScoreCandidates(fallbackCandidates, popups, false, default(NativeMethods.RECT), out fbChosen, out fbBestScore, out fbPopupOverlap);
                    if (fbPopupOverlap <= chosenPopupOverlap)
                    {
                        chosen = fbChosen;
                        placementMode = isRightClickCompact ? "shape-fallback-right-click" : "shape-fallback-anchor";
                    }
                }
            }

            if (logPlacement)
            {
                Logger.Info(string.Format(
                    "PositionSmart host={0} trigger={1} mode={2} anchor=({3},{4}) viewport=({5},{6})-({7},{8}) shapeValid={9} shape=({10},{11})-({12},{13}) chosen=({14},{15})-({16},{17}) popups={18}",
                    _shownHost,
                    _shownTrigger,
                    placementMode,
                    _shownAnchorPx.X,
                    _shownAnchorPx.Y,
                    bounds.Left,
                    bounds.Top,
                    bounds.Right,
                    bounds.Bottom,
                    _shownShapeRectValid,
                    _shownShapeRect.Left,
                    _shownShapeRect.Top,
                    _shownShapeRect.Right,
                    _shownShapeRect.Bottom,
                    chosen.Left,
                    chosen.Top,
                    chosen.Right,
                    chosen.Bottom,
                    popups.Count
                ));
            }

            int winX = chosen.Left - marginPx;
            int winY = chosen.Top - marginPx;
            uint flags = NativeMethods.SWP_NOSIZE | NativeMethods.SWP_SHOWWINDOW;
            if (!forceActivate)
            {
                flags |= NativeMethods.SWP_NOACTIVATE;
            }
            NativeMethods.SetWindowPos(_hwnd, NativeMethods.HWND_TOPMOST, winX, winY, 0, 0, flags);
        }

        private static bool TryGetNearPopupUnion(
            List<NativeMethods.RECT> popups,
            NativeMethods.POINT anchorPx,
            int nearPad,
            out NativeMethods.RECT unionPopup)
        {
            unionPopup = default(NativeMethods.RECT);
            bool anyNear = false;
            foreach (NativeMethods.RECT p in popups)
            {
                NativeMethods.RECT expanded = p.Inflate(nearPad);
                if (expanded.Contains(anchorPx))
                {
                    if (!anyNear)
                    {
                        unionPopup = p;
                        anyNear = true;
                    }
                    else
                    {
                        unionPopup.Left = Math.Min(unionPopup.Left, p.Left);
                        unionPopup.Top = Math.Min(unionPopup.Top, p.Top);
                        unionPopup.Right = Math.Max(unionPopup.Right, p.Right);
                        unionPopup.Bottom = Math.Max(unionPopup.Bottom, p.Bottom);
                    }
                }
            }
            return anyNear;
        }

        private static void AppendRightClickCandidates(
            List<NativeMethods.RECT> candidates,
            NativeMethods.POINT anchorPx,
            List<NativeMethods.RECT> popups,
            NativeMethods.RECT bounds,
            int visW,
            int visH,
            int edgePad,
            double scale)
        {
            // Right-click on a visual object: avoid native context menu + Mini Toolbar.
            // Prefer cleanly ABOVE the menu/toolbar centered near the click; if top space is tight,
            // drop cleanly beside the menu, always clamped inside the document viewport.
            int nearPad = (int)Math.Round(120 * scale);
            NativeMethods.RECT unionPopup;
            if (TryGetNearPopupUnion(popups, anchorPx, nearPad, out unionPopup))
            {
                int centerTopX = anchorPx.X - visW / 2;
                int midLowerLeftY = unionPopup.Height >= visH
                    ? Math.Min(unionPopup.Bottom - visH, Math.Max(unionPopup.Top, anchorPx.Y + (int)Math.Round(24 * scale)))
                    : unionPopup.Top;
                int rightSideY = unionPopup.Height >= visH
                    ? Math.Min(unionPopup.Bottom - visH, Math.Max(unionPopup.Top, anchorPx.Y - visH / 2))
                    : unionPopup.Top;
                // 1. Cleanly above the native menu & Mini Toolbar
                candidates.Add(MakeClampedRect(centerTopX, unionPopup.Top - visH - 4, visW, visH, bounds, edgePad));
                // 2. Middle-lower-left beside the menu
                candidates.Add(MakeClampedRect(unionPopup.Left - visW - 4, midLowerLeftY, visW, visH, bounds, edgePad));
                // 3. Top-left aligned above the menu
                candidates.Add(MakeClampedRect(unionPopup.Left, unionPopup.Top - visH - 4, visW, visH, bounds, edgePad));
                // 4. Right side beside the menu
                candidates.Add(MakeClampedRect(unionPopup.Right + 4, rightSideY, visW, visH, bounds, edgePad));
                // 5. Lower-left aligned near bottom of the menu
                candidates.Add(MakeClampedRect(unionPopup.Left - visW - 4, unionPopup.Bottom - visH, visW, visH, bounds, edgePad));
                // 6. Cleanly below the menu
                candidates.Add(MakeClampedRect(centerTopX, unionPopup.Bottom + 4, visW, visH, bounds, edgePad));
            }
            else
            {
                // Before the context menu finishes opening, stay cleanly above the Mini Toolbar zone
                // (avoiding the below-right quadrant where Office opens its right-click menu).
                int centerTopX = anchorPx.X - visW / 2;
                int aboveY = anchorPx.Y - visH - (int)Math.Round(56 * scale);
                int sidePad = (int)Math.Round(16 * scale);
                if (aboveY >= bounds.Top + edgePad)
                {
                    candidates.Add(MakeClampedRect(centerTopX, aboveY, visW, visH, bounds, edgePad));
                    candidates.Add(MakeClampedRect(anchorPx.X - visW - sidePad, anchorPx.Y + sidePad, visW, visH, bounds, edgePad));
                    candidates.Add(MakeClampedRect(anchorPx.X + sidePad, anchorPx.Y - visH - sidePad, visW, visH, bounds, edgePad));
                }
                else
                {
                    candidates.Add(MakeClampedRect(anchorPx.X - visW - sidePad, anchorPx.Y + sidePad, visW, visH, bounds, edgePad));
                    candidates.Add(MakeClampedRect(anchorPx.X - visW - sidePad, anchorPx.Y - visH / 2, visW, visH, bounds, edgePad));
                    candidates.Add(MakeClampedRect(anchorPx.X + sidePad, anchorPx.Y - visH - sidePad, visW, visH, bounds, edgePad));
                    candidates.Add(MakeClampedRect(centerTopX, aboveY, visW, visH, bounds, edgePad));
                }
            }
        }

        private static void AppendAnchorCandidates(
            List<NativeMethods.RECT> candidates,
            NativeMethods.POINT anchorPx,
            int baseX,
            int baselineTop,
            int baselineBottom,
            List<NativeMethods.RECT> popups,
            NativeMethods.RECT bounds,
            int visW,
            int visH,
            int edgePad,
            int belowOffset,
            int aboveOffset,
            double scale)
        {
            // 1. Default: cleanly below selection (avoids Office Mini Toolbar which normally appears ABOVE)
            NativeMethods.RECT primary = MakeClampedRect(baseX, baselineBottom + belowOffset, visW, visH, bounds, edgePad);
            candidates.Add(primary);

            // 2. If colliding with any Office popup, push strictly past it
            NativeMethods.RECT unionPopup = default(NativeMethods.RECT);
            bool anyHit = false;
            foreach (NativeMethods.RECT p in popups)
            {
                if (primary.IntersectsWith(p))
                {
                    if (!anyHit)
                    {
                        unionPopup = p;
                        anyHit = true;
                    }
                    else
                    {
                        unionPopup.Left = Math.Min(unionPopup.Left, p.Left);
                        unionPopup.Top = Math.Min(unionPopup.Top, p.Top);
                        unionPopup.Right = Math.Max(unionPopup.Right, p.Right);
                        unionPopup.Bottom = Math.Max(unionPopup.Bottom, p.Bottom);
                    }
                }
            }

            if (anyHit)
            {
                // Push further below the toolbar/popup
                candidates.Add(MakeClampedRect(baseX, unionPopup.Bottom + 4, visW, visH, bounds, edgePad));
                // Try cleanly above the popup
                candidates.Add(MakeClampedRect(baseX, unionPopup.Top - visH - 4, visW, visH, bounds, edgePad));
                // Try cleanly to the right of the popup
                candidates.Add(MakeClampedRect(unionPopup.Right + 4, baselineBottom + (int)Math.Round(8 * scale), visW, visH, bounds, edgePad));
                // Try cleanly to the left of the popup
                candidates.Add(MakeClampedRect(unionPopup.Left - visW - 4, baselineBottom + (int)Math.Round(8 * scale), visW, visH, bounds, edgePad));
            }

            // Additional fallback positions around the selection anchor
            candidates.Add(MakeClampedRect(baseX, baselineTop - visH - aboveOffset, visW, visH, bounds, edgePad));
            candidates.Add(MakeClampedRect(anchorPx.X + (int)Math.Round(18 * scale), baselineBottom + belowOffset, visW, visH, bounds, edgePad));
            candidates.Add(MakeClampedRect(anchorPx.X - visW - (int)Math.Round(18 * scale), baselineBottom + belowOffset, visW, visH, bounds, edgePad));
        }

        private static long ComputePopupOverlap(NativeMethods.RECT cand, List<NativeMethods.RECT> popups)
        {
            long overlap = 0;
            foreach (NativeMethods.RECT p in popups)
            {
                overlap += cand.OverlapArea(p);
            }
            return overlap;
        }

        private static bool TryScoreCandidates(
            List<NativeMethods.RECT> candidates,
            List<NativeMethods.RECT> popups,
            bool avoidShape,
            NativeMethods.RECT shapeAvoidRect,
            out NativeMethods.RECT chosen,
            out long bestScore,
            out long chosenPopupOverlap)
        {
            chosen = candidates[0];
            bestScore = long.MaxValue;
            chosenPopupOverlap = long.MaxValue;
            foreach (NativeMethods.RECT cand in candidates)
            {
                long popupOverlap = ComputePopupOverlap(cand, popups);
                long shapeOverlap = avoidShape ? cand.OverlapArea(shapeAvoidRect) : 0;
                // Strongly prioritize zero overlap with native context menus / Mini Toolbars,
                // and secondarily avoid overlapping the selected visual object itself.
                long score = popupOverlap * 100L + shapeOverlap;
                if (score == 0)
                {
                    chosen = cand;
                    bestScore = 0;
                    chosenPopupOverlap = 0;
                    return true;
                }
                if (score < bestScore)
                {
                    bestScore = score;
                    chosen = cand;
                    chosenPopupOverlap = popupOverlap;
                }
            }
            return false;
        }

        private static NativeMethods.RECT GetOfficeDocumentViewportRect(
            string host,
            IntPtr mainOfficeHwnd,
            NativeMethods.POINT anchorPx,
            NativeMethods.RECT fallbackWork,
            int visW,
            int visH,
            int edgePad)
        {
            if (mainOfficeHwnd == IntPtr.Zero || string.IsNullOrEmpty(host))
            {
                return fallbackWork;
            }

            string[] classPriority;
            if (string.Equals(host, "word", StringComparison.OrdinalIgnoreCase))
            {
                classPriority = new string[] { "_WwG" };
            }
            else if (string.Equals(host, "excel", StringComparison.OrdinalIgnoreCase))
            {
                classPriority = new string[] { "EXCEL7" };
            }
            else if (string.Equals(host, "powerpoint", StringComparison.OrdinalIgnoreCase))
            {
                classPriority = new string[] { "paneClassDC", "mdiClass", "MDIClient" };
            }
            else if (string.Equals(host, "pdf", StringComparison.OrdinalIgnoreCase))
            {
                NativeMethods.RECT bestPdf = default(NativeMethods.RECT);
                long bestPdfArea = long.MaxValue;
                bool foundPdf = false;
                try
                {
                    NativeMethods.EnumChildWindows(mainOfficeHwnd, delegate(IntPtr h, IntPtr lp)
                    {
                        if (!NativeMethods.IsWindowVisible(h)) return true;
                        if (!string.Equals(NativeMethods.GetClassNameStr(h), "AVL_AVView", StringComparison.OrdinalIgnoreCase)) return true;
                        NativeMethods.RECT r;
                        if (!NativeMethods.GetWindowRect(h, out r)) return true;
                        NativeMethods.RECT clipped = NativeMethods.RECT.Intersect(r, fallbackWork);
                        if (clipped.Width < visW + edgePad * 2 || clipped.Height < visH + edgePad * 2) return true;
                        if (!clipped.Contains(anchorPx)) return true;
                        long area = (long)clipped.Width * clipped.Height;
                        if (area < bestPdfArea)
                        {
                            bestPdfArea = area;
                            bestPdf = clipped;
                            foundPdf = true;
                        }
                        return true;
                    }, IntPtr.Zero);
                }
                catch { }
                return foundPdf ? bestPdf : fallbackWork;
            }
            else
            {
                return fallbackWork;
            }

            int minW = visW + edgePad * 2;
            int minH = visH + edgePad * 2;

            List<KeyValuePair<string, NativeMethods.RECT>> matches = new List<KeyValuePair<string, NativeMethods.RECT>>();
            try
            {
                NativeMethods.EnumChildWindows(mainOfficeHwnd, delegate(IntPtr h, IntPtr lp)
                {
                    if (!NativeMethods.IsWindowVisible(h)) return true;
                    string cls = NativeMethods.GetClassNameStr(h);
                    if (string.IsNullOrEmpty(cls)) return true;
                    bool wanted = false;
                    for (int i = 0; i < classPriority.Length; i++)
                    {
                        if (string.Equals(cls, classPriority[i], StringComparison.OrdinalIgnoreCase))
                        {
                            wanted = true;
                            break;
                        }
                    }
                    if (!wanted) return true;

                    NativeMethods.RECT r;
                    if (!NativeMethods.GetWindowRect(h, out r)) return true;
                    NativeMethods.RECT clipped = NativeMethods.RECT.Intersect(r, fallbackWork);
                    if (clipped.Width >= minW && clipped.Height >= minH)
                    {
                        matches.Add(new KeyValuePair<string, NativeMethods.RECT>(cls, clipped));
                    }
                    return true;
                }, IntPtr.Zero);
            }
            catch
            {
                return fallbackWork;
            }

            if (matches.Count == 0)
            {
                return fallbackWork;
            }

            for (int p = 0; p < classPriority.Length; p++)
            {
                string targetCls = classPriority[p];
                bool found = false;
                NativeMethods.RECT best = default(NativeMethods.RECT);
                bool bestContainsAnchor = false;
                long bestArea = -1;

                foreach (KeyValuePair<string, NativeMethods.RECT> m in matches)
                {
                    if (!string.Equals(m.Key, targetCls, StringComparison.OrdinalIgnoreCase)) continue;
                    bool containsAnchor = m.Value.Contains(anchorPx);
                    long area = (long)m.Value.Width * m.Value.Height;
                    if (!found ||
                        (containsAnchor && !bestContainsAnchor) ||
                        (containsAnchor == bestContainsAnchor && area > bestArea))
                    {
                        found = true;
                        best = m.Value;
                        bestContainsAnchor = containsAnchor;
                        bestArea = area;
                    }
                }

                if (found)
                {
                    return best;
                }
            }

            return fallbackWork;
        }

        private static NativeMethods.RECT MakeClampedRect(int x, int y, int w, int h, NativeMethods.RECT work, int pad)
        {
            int cx = x;
            int cy = y;
            if (cx + w > work.Right - pad) cx = work.Right - pad - w;
            if (cx < work.Left + pad) cx = work.Left + pad;
            if (cy + h > work.Bottom - pad) cy = work.Bottom - pad - h;
            if (cy < work.Top + pad) cy = work.Top + pad;

            NativeMethods.RECT r;
            r.Left = cx;
            r.Top = cy;
            r.Right = cx + w;
            r.Bottom = cy + h;
            return r;
        }

        private List<NativeMethods.RECT> GetOfficePopupRects(uint officePid, IntPtr mainOfficeHwnd, double scale, int inflatePx)
        {
            List<NativeMethods.RECT> result = new List<NativeMethods.RECT>();
            if (officePid == 0) return result;

            int minW = (int)Math.Round(24 * scale);
            int minH = (int)Math.Round(18 * scale);
            int maxW = (int)Math.Round(820 * scale);
            int maxH = (int)Math.Round(960 * scale);

            NativeMethods.EnumWindows(delegate(IntPtr h, IntPtr lp)
            {
                if (h == _hwnd || h == mainOfficeHwnd) return true;
                if (!NativeMethods.IsWindowVisible(h)) return true;

                uint pid;
                NativeMethods.GetWindowThreadProcessId(h, out pid);
                if (pid != officePid) return true;
                if (NativeMethods.IsWindowCloaked(h)) return true;

                NativeMethods.RECT r;
                if (!NativeMethods.GetWindowRect(h, out r)) return true;
                int w = r.Width;
                int hgt = r.Height;
                if (w < minW || hgt < minH || w > maxW || hgt > maxH) return true;

                string cls = NativeMethods.GetClassNameStr(h);
                int style = NativeMethods.GetWindowLong(h, NativeMethods.GWL_STYLE);
                int exStyle = NativeMethods.GetWindowLong(h, NativeMethods.GWL_EXSTYLE);
                bool isPopupClass =
                    cls == "#32768" ||
                    cls.IndexOf("Net UI Tool Window", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    cls.IndexOf("MsoCommandBarPopup", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    cls.IndexOf("NetUI", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    cls.IndexOf("bosa_sdm", StringComparison.OrdinalIgnoreCase) >= 0;
                bool isFloatingPopup = ((uint)style & NativeMethods.WS_POPUP) != 0 ||
                                       (exStyle & NativeMethods.WS_EX_TOPMOST) != 0;

                if (isPopupClass || isFloatingPopup)
                {
                    result.Add(r.Inflate(inflatePx));
                }
                return true;
            }, IntPtr.Zero);

            return result;
        }

        private void StartSseListener()
        {
            _sseThread = new Thread(SseLoop);
            _sseThread.IsBackground = true;
            _sseThread.Name = "GeminiBubbleSse";
            _sseThread.Start();
        }

        private void SseLoop()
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
                    if (IsLoopbackUrl(url)) req.Proxy = null;
                    _activeSseRequest = req;

                    using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                    using (Stream stream = resp.GetResponseStream())
                    using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        backoffMs = 1000;
                        string currentEvent = "";
                        StringBuilder dataBuf = new StringBuilder();

                        while (!_shuttingDown)
                        {
                            string line = reader.ReadLine();
                            if (line == null) break;

                            if (line.Length == 0)
                            {
                                if (currentEvent == "selection" && dataBuf.Length > 0)
                                {
                                    HandleSelectionJson(dataBuf.ToString());
                                }
                                else if (currentEvent == "focus_taskpane" && dataBuf.Length > 0)
                                {
                                    HandleFocusTaskpaneJson(dataBuf.ToString());
                                }
                                currentEvent = "";
                                dataBuf.Length = 0;
                            }
                            else if (line.StartsWith("event:"))
                            {
                                currentEvent = line.Substring(6).Trim();
                            }
                            else if (line.StartsWith("data:"))
                            {
                                if (dataBuf.Length > 0) dataBuf.Append("\n");
                                dataBuf.Append(line.Substring(5).Trim());
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    if (!_shuttingDown)
                    {
                        Logger.Error("SSE reconnect in " + backoffMs + "ms: " + ex.Message);
                    }
                }
                finally
                {
                    _activeSseRequest = null;
                }

                if (_shuttingDown) break;
                Thread.Sleep(backoffMs);
                backoffMs = Math.Min(5000, backoffMs * 2);
            }
        }

        private void HandleSelectionJson(string jsonText)
        {
            try
            {
                Dictionary<string, object> dict = _json.Deserialize<Dictionary<string, object>>(jsonText);
                if (dict == null) return;

                SelectionState state = new SelectionState();
                object v;
                if (dict.TryGetValue("host", out v) && v != null) state.Host = Convert.ToString(v);
                if (dict.TryGetValue("hasSelection", out v) && v != null) state.HasSelection = Convert.ToBoolean(v);
                if (dict.TryGetValue("source", out v) && v != null) state.Source = Convert.ToString(v);
                if (dict.TryGetValue("label", out v) && v != null) state.Label = Convert.ToString(v);
                if (dict.TryGetValue("text", out v) && v != null) state.Text = Convert.ToString(v);
                if (dict.TryGetValue("kind", out v) && v != null) state.Kind = Convert.ToString(v);
                if (string.IsNullOrEmpty(state.Kind)) state.Kind = "text";
                if (dict.TryGetValue("boundsPt", out v) && v != null)
                {
                    Dictionary<string, object> b = v as Dictionary<string, object>;
                    if (b != null)
                    {
                        object bl, bt, bw, bh;
                        if (b.TryGetValue("left", out bl) && bl != null &&
                            b.TryGetValue("top", out bt) && bt != null &&
                            b.TryGetValue("width", out bw) && bw != null &&
                            b.TryGetValue("height", out bh) && bh != null)
                        {
                            double dl = Convert.ToDouble(bl);
                            double dt = Convert.ToDouble(bt);
                            double dw = Convert.ToDouble(bw);
                            double dh = Convert.ToDouble(bh);
                            if (dw > 0 && dh > 0)
                            {
                                state.HasBoundsPt = true;
                                state.BoundsLeftPt = dl;
                                state.BoundsTopPt = dt;
                                state.BoundsWidthPt = dw;
                                state.BoundsHeightPt = dh;
                            }
                        }
                    }
                }
                if (dict.TryGetValue("updatedAt", out v) && v != null) state.UpdatedAt = Convert.ToInt64(v);
                if (dict.TryGetValue("gestureId", out v) && v != null) state.GestureId = Convert.ToInt64(v);
                if (dict.TryGetValue("reason", out v) && v != null) state.Reason = Convert.ToString(v);

                lock (_selLock)
                {
                    if (!string.IsNullOrEmpty(state.Host) && state.UpdatedAt > 0)
                    {
                        long prevTs;
                        if (_lastSelectionUpdatedAtByHost.TryGetValue(state.Host, out prevTs))
                        {
                            // Drop slightly older out-of-order updates while allowing clock/restart resets
                            long pendingId = Interlocked.Read(ref _pendingGestureId);
                            bool isCurrentGesture = state.GestureId > 0 && state.GestureId == pendingId;
                            if (state.UpdatedAt < prevTs && (prevTs - state.UpdatedAt) < 5000 && !isCurrentGesture)
                            {
                                return;
                            }
                        }
                        _lastSelectionUpdatedAtByHost[state.Host] = state.UpdatedAt;
                    }
                    _latestSelection = state;
                }

                Dispatcher.BeginInvoke(new Action(delegate
                {
            if (!state.HasSelection)
            {
                if (string.Equals(state.Host, "word", StringComparison.OrdinalIgnoreCase))
                {
                    _lastWordVisualRectValid = false;
                }
                if (_isCompactShown && string.Equals(_shownHost, state.Host, StringComparison.OrdinalIgnoreCase))
                {
                    // Preserve any active pending gesture so a subsequent commit (e.g. double-click) still pops up
                    HideBubble(false, true);
                }
            }
                    else
                    {
                        if (_pendingGestureTick == 0)
                        {
                            if (string.Equals(state.Kind, "visual", StringComparison.OrdinalIgnoreCase) && state.GestureId > 0)
                            {
                                Logger.Info(string.Format(
                                    "Visual probe arrived with no pending gesture (host={0}, gestureId={1}, reason={2})",
                                    state.Host,
                                    state.GestureId,
                                    state.Reason
                                ));
                            }
                            return;
                        }

                        bool exactGesture = state.GestureId > 0 && state.GestureId == _pendingGestureId;
                        bool staleGesture = state.GestureId > 0 && state.GestureId != _pendingGestureId;
                        if (staleGesture) return;

                        bool freshOfficeEvent = state.GestureId == 0 && (
                            string.IsNullOrEmpty(state.Reason) ||
                            string.Equals(state.Reason, "selection_event", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(state.Reason, "focus", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(state.Reason, "manual", StringComparison.OrdinalIgnoreCase)
                        );
                        bool fallbackAllowed = _pendingProbeState == ProbeState.Failed;

                        if (exactGesture || freshOfficeEvent || fallbackAllowed)
                        {
                            TryShowFromPendingGesture(exactGesture || freshOfficeEvent);
                        }
                    }
                }));
            }
            catch (Exception ex)
            {
                Logger.Error("Parse selection JSON failed: " + ex.Message);
            }
        }

        private void SendSelectionProbe(string host, long gestureId, IntPtr officeHwnd)
        {
            if (_shuttingDown) return;
            try
            {
                Dictionary<string, object> payload = new Dictionary<string, object>();
                payload["host"] = host;
                payload["gestureId"] = gestureId;
                payload["windowKey"] = officeHwnd.ToInt64().ToString();

                byte[] bytes = Encoding.UTF8.GetBytes(_json.Serialize(payload));
                string url = _hubBaseUrl + "/api/selection/probe";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.ContentLength = bytes.Length;
                req.Timeout = 1500;
                req.ReadWriteTimeout = 1500;
                if (IsLoopbackUrl(url)) req.Proxy = null;

                using (Stream reqStream = req.GetRequestStream())
                {
                    reqStream.Write(bytes, 0, bytes.Length);
                }
                string respText = "";
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream respStream = resp.GetResponseStream())
                using (StreamReader reader = new StreamReader(respStream, Encoding.UTF8))
                {
                    respText = reader.ReadToEnd();
                }

                int listenerCount = 1;
                bool deferred = false;
                if (!string.IsNullOrEmpty(respText))
                {
                    Dictionary<string, object> dict = _json.Deserialize<Dictionary<string, object>>(respText);
                    if (dict != null)
                    {
                        object v;
                        if (dict.TryGetValue("listenerCount", out v) && v != null) listenerCount = Convert.ToInt32(v);
                        if (dict.TryGetValue("deferred", out v) && v != null) deferred = Convert.ToBoolean(v);
                    }
                }

                Dispatcher.BeginInvoke(new Action(delegate
                {
                    if (_pendingGestureId != gestureId || _pendingGestureTick == 0) return;
                    if (listenerCount == 0)
                    {
                        ClearPendingGesture();
                    }
                    else if (deferred)
                    {
                        _pendingProbeState = ProbeState.Deferred;
                    }
                    else
                    {
                        _pendingProbeState = ProbeState.Probed;
                    }
                }));
            }
            catch (Exception ex)
            {
                if (!_shuttingDown)
                {
                    Logger.Error("SendSelectionProbe failed: " + ex.Message);
                }
                Dispatcher.BeginInvoke(new Action(delegate
                {
                    if (_pendingGestureId != gestureId || _pendingGestureTick == 0) return;
                    _pendingProbeState = ProbeState.Failed;
                    if (_clock.ElapsedMilliseconds - _pendingGestureTick >= 240)
                    {
                        TryShowFromPendingGesture(false);
                    }
                }));
            }
        }

        private void PostBubbleAction(string action, string host, string prompt, SelectionState selection)
        {
            try
            {
                Dictionary<string, object> payload = new Dictionary<string, object>();
                payload["action"] = action;
                if (!string.IsNullOrEmpty(host)) payload["host"] = host;
                if (!string.IsNullOrEmpty(prompt)) payload["prompt"] = prompt;
                if (selection != null && selection.HasSelection && !string.IsNullOrEmpty(selection.Text))
                {
                    Dictionary<string, object> sel = new Dictionary<string, object>();
                    sel["source"] = selection.Source ?? "";
                    sel["label"] = selection.Label ?? "当前选区";
                    sel["text"] = selection.Text;
                    if (!string.IsNullOrEmpty(selection.Kind)) sel["kind"] = selection.Kind;
                    payload["selection"] = sel;
                }

                byte[] bytes = Encoding.UTF8.GetBytes(_json.Serialize(payload));
                string url = _hubBaseUrl + "/api/bubble/action";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(url);
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.ContentLength = bytes.Length;
                req.Timeout = 5000;
                if (IsLoopbackUrl(url)) req.Proxy = null;

                using (Stream reqStream = req.GetRequestStream())
                {
                    reqStream.Write(bytes, 0, bytes.Length);
                }
                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                {
                    // response drained cleanly
                }
            }
            catch (Exception ex)
            {
                Logger.Error("PostBubbleAction failed: " + ex.Message);
            }
        }

        private void HandleFocusTaskpaneJson(string jsonText)
        {
            try
            {
                Dictionary<string, object> dict = _json.Deserialize<Dictionary<string, object>>(jsonText);
                if (dict == null) return;
                object v;
                string host = (dict.TryGetValue("host", out v) && v != null) ? Convert.ToString(v) : "";
                if (string.IsNullOrEmpty(host)) return;

                Dispatcher.BeginInvoke(new Action(delegate
                {
                    if (IsExpanded) return;
                    if (string.Equals(host, "pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        ThreadPool.QueueUserWorkItem(delegate { TryFocusPdfSidebar(); });
                        return;
                    }
                    IntPtr fgHwnd;
                    uint fgPid;
                    string fgHost;
                    if (!TryGetForegroundOffice(out fgHwnd, out fgPid, out fgHost)) return;
                    if (!string.Equals(fgHost, host, StringComparison.OrdinalIgnoreCase)) return;

                    IntPtr targetHwnd = fgHwnd;
                    ThreadPool.QueueUserWorkItem(delegate
                    {
                        TryFocusTaskpaneWebView(targetHwnd, true);
                    });
                }));
            }
            catch (Exception ex)
            {
                Logger.Error("Parse focus_taskpane JSON failed: " + ex.Message);
            }
        }

        private void DismissOfficeContextMenus(uint officePid, IntPtr mainOfficeHwnd)
        {
            if (officePid == 0 && mainOfficeHwnd == IntPtr.Zero) return;
            try
            {
                List<IntPtr> popups = new List<IntPtr>();
                if (officePid != 0)
                {
                    NativeMethods.EnumWindows(delegate(IntPtr h, IntPtr lp)
                    {
                        if (h == _hwnd || h == mainOfficeHwnd) return true;
                        if (!NativeMethods.IsWindowVisible(h)) return true;
                        uint pid;
                        NativeMethods.GetWindowThreadProcessId(h, out pid);
                        if (pid != officePid) return true;
                        if (NativeMethods.IsWindowCloaked(h)) return true;

                        string cls = NativeMethods.GetClassNameStr(h);
                        if (cls == "#32768" ||
                            cls.IndexOf("Net UI Tool Window", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            cls.IndexOf("MsoCommandBarPopup", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            popups.Add(h);
                        }
                        return true;
                    }, IntPtr.Zero);
                }

                foreach (IntPtr p in popups)
                {
                    NativeMethods.PostMessage(p, NativeMethods.WM_CANCELMODE, IntPtr.Zero, IntPtr.Zero);
                    NativeMethods.PostMessage(p, NativeMethods.WM_KEYDOWN, new IntPtr(NativeMethods.VK_ESCAPE), IntPtr.Zero);
                    NativeMethods.PostMessage(p, NativeMethods.WM_KEYUP, new IntPtr(NativeMethods.VK_ESCAPE), IntPtr.Zero);
                }
                if (mainOfficeHwnd != IntPtr.Zero)
                {
                    NativeMethods.PostMessage(mainOfficeHwnd, NativeMethods.WM_CANCELMODE, IntPtr.Zero, IntPtr.Zero);
                }
            }
            catch
            {
                // Non-fatal
            }
        }

        private static bool IsFocusInsideTaskpane(uint officeTid, IntPtr chromeHwnd, IntPtr renderHwnd, out IntPtr focusedHwnd)
        {
            focusedHwnd = IntPtr.Zero;
            if (officeTid == 0) return false;
            NativeMethods.GUITHREADINFO gti = new NativeMethods.GUITHREADINFO();
            gti.cbSize = Marshal.SizeOf(typeof(NativeMethods.GUITHREADINFO));
            if (!NativeMethods.GetGUIThreadInfo(officeTid, ref gti)) return false;
            focusedHwnd = gti.hwndFocus;
            if (focusedHwnd == IntPtr.Zero) return false;
            if (focusedHwnd == chromeHwnd) return true;
            if (renderHwnd != IntPtr.Zero && focusedHwnd == renderHwnd) return true;
            IntPtr cur = focusedHwnd;
            for (int depth = 0; depth < 8 && cur != IntPtr.Zero; depth++)
            {
                cur = NativeMethods.GetParent(cur);
                if (cur == chromeHwnd) return true;
            }
            return false;
        }

        private static bool FindTaskpaneWebViewWindows(IntPtr officeHwnd, out IntPtr chromeHwnd, out IntPtr renderHwnd)
        {
            chromeHwnd = IntPtr.Zero;
            renderHwnd = IntPtr.Zero;

            IntPtr bestGemini = IntPtr.Zero;
            long bestGeminiArea = -1;
            IntPtr bestFallback = IntPtr.Zero;
            long bestFallbackArea = -1;

            NativeMethods.EnumChildWindows(officeHwnd, delegate(IntPtr h, IntPtr lp)
            {
                if (!NativeMethods.IsWindowVisible(h) || !NativeMethods.IsWindowEnabled(h)) return true;
                string cls = NativeMethods.GetClassNameStr(h);
                if (!string.Equals(cls, "Chrome_WidgetWin_1", StringComparison.Ordinal)) return true;

                NativeMethods.RECT r;
                if (!NativeMethods.GetWindowRect(h, out r)) return true;
                if (r.Width < 120 || r.Height < 80) return true;

                long area = (long)r.Width * r.Height;
                string title = NativeMethods.GetWindowTextStr(h);
                if (title.IndexOf("Gemini", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    if (area > bestGeminiArea)
                    {
                        bestGemini = h;
                        bestGeminiArea = area;
                    }
                }
                else if (r.Width >= 200 && area > bestFallbackArea)
                {
                    bestFallback = h;
                    bestFallbackArea = area;
                }
                return true;
            }, IntPtr.Zero);

            chromeHwnd = bestGemini != IntPtr.Zero ? bestGemini : bestFallback;
            if (chromeHwnd == IntPtr.Zero) return false;

            IntPtr foundRender = IntPtr.Zero;
            NativeMethods.EnumChildWindows(chromeHwnd, delegate(IntPtr h, IntPtr lp)
            {
                if (!NativeMethods.IsWindowVisible(h)) return true;
                string cls = NativeMethods.GetClassNameStr(h);
                if (string.Equals(cls, "Chrome_RenderWidgetHostHWND", StringComparison.Ordinal))
                {
                    foundRender = h;
                    return false;
                }
                return true;
            }, IntPtr.Zero);
            renderHwnd = foundRender;
            return true;
        }

        private static AutomationElement FindComposerEditElement(AutomationElement container)
        {
            try
            {
                AutomationElement byId = container.FindFirst(
                    TreeScope.Descendants,
                    new AndCondition(
                        new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit),
                        new PropertyCondition(AutomationElement.AutomationIdProperty, "gemini-office-composer")
                    )
                );
                if (byId != null && byId.Current.IsKeyboardFocusable && !byId.Current.IsOffscreen)
                {
                    return byId;
                }
            }
            catch
            {
                // Fall back to name/position scan below
            }

            AutomationElementCollection edits = container.FindAll(
                TreeScope.Descendants,
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit)
            );
            AutomationElement namedMatch = null;
            AutomationElement bottomFallback = null;
            double bottomY = double.MinValue;

            foreach (AutomationElement ed in edits)
            {
                try
                {
                    if (!ed.Current.IsKeyboardFocusable || ed.Current.IsOffscreen) continue;
                    string name = ed.Current.Name ?? "";
                    if (name.IndexOf("输入指令", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("已引用", StringComparison.OrdinalIgnoreCase) >= 0 ||
                        name.IndexOf("补充说明", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        namedMatch = ed;
                        break;
                    }
                    Rect rect = ed.Current.BoundingRectangle;
                    if (!rect.IsEmpty && rect.Bottom > bottomY)
                    {
                        bottomY = rect.Bottom;
                        bottomFallback = ed;
                    }
                }
                catch
                {
                    // skip detached elements
                }
            }

            return namedMatch != null ? namedMatch : bottomFallback;
        }

        private static bool TryWin32FocusHwnd(IntPtr officeHwnd, IntPtr targetHwnd, uint officeTid, IntPtr chromeHwnd, IntPtr renderHwnd)
        {
            uint curTid = NativeMethods.GetCurrentThreadId();
            uint targetPid;
            uint targetTid = NativeMethods.GetWindowThreadProcessId(targetHwnd, out targetPid);
            bool attachedOffice = false;
            bool attachedTarget = false;
            try
            {
                if (officeTid != 0 && officeTid != curTid)
                {
                    attachedOffice = NativeMethods.AttachThreadInput(curTid, officeTid, true);
                }
                if (targetTid != 0 && targetTid != curTid && targetTid != officeTid)
                {
                    attachedTarget = NativeMethods.AttachThreadInput(curTid, targetTid, true);
                }
                IntPtr prev = NativeMethods.SetFocus(targetHwnd);
                int err = Marshal.GetLastWin32Error();
                IntPtr afterFocus;
                bool ok = IsFocusInsideTaskpane(officeTid, chromeHwnd, renderHwnd, out afterFocus);
                if (!ok)
                {
                    Logger.Info(string.Format(
                        "TryFocusTaskpaneWebView Win32 fallback miss: target=0x{0:X} prev=0x{1:X} err={2} attachedOffice={3} attachedTarget={4} after=0x{5:X}",
                        targetHwnd.ToInt64(), prev.ToInt64(), err, attachedOffice, attachedTarget, afterFocus.ToInt64()
                    ));
                }
                return ok;
            }
            catch (Exception ex)
            {
                Logger.Error("TryWin32FocusHwnd failed: " + ex.Message);
                return false;
            }
            finally
            {
                if (attachedTarget) NativeMethods.AttachThreadInput(curTid, targetTid, false);
                if (attachedOffice) NativeMethods.AttachThreadInput(curTid, officeTid, false);
            }
        }

        private static void TryFocusPdfSidebar()
        {
            try
            {
                IntPtr sidebarHwnd = IntPtr.Zero;
                NativeMethods.EnumWindows(delegate(IntPtr h, IntPtr lp)
                {
                    if (!NativeMethods.IsWindowVisible(h)) return true;
                    string cls = NativeMethods.GetClassNameStr(h);
                    if (!string.Equals(cls, "Chrome_WidgetWin_1", StringComparison.OrdinalIgnoreCase)) return true;
                    string title = NativeMethods.GetWindowTextStr(h);
                    if (!string.IsNullOrEmpty(title) && title.IndexOf("Gemini Office · PDF", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        sidebarHwnd = h;
                        return false;
                    }
                    return true;
                }, IntPtr.Zero);

                if (sidebarHwnd == IntPtr.Zero) return;
                NativeMethods.SetForegroundWindow(sidebarHwnd);
                Thread.Sleep(30);
                try
                {
                    AutomationElement container = AutomationElement.FromHandle(sidebarHwnd);
                    if (container != null)
                    {
                        AutomationElement composerEdit = FindComposerEditElement(container);
                        if (composerEdit != null)
                        {
                            composerEdit.SetFocus();
                        }
                    }
                }
                catch { }
            }
            catch (Exception ex)
            {
                Logger.Error("TryFocusPdfSidebar failed: " + ex.Message);
            }
        }

        private static void TryFocusTaskpaneWebView(IntPtr officeHwnd, bool skipIfAlreadyFocused)
        {
            if (officeHwnd == IntPtr.Zero) return;
            try
            {
                IntPtr fg = NativeMethods.GetForegroundWindow();
                uint officePid;
                uint officeTid = NativeMethods.GetWindowThreadProcessId(officeHwnd, out officePid);
                if (fg != IntPtr.Zero && fg != officeHwnd)
                {
                    IntPtr fgRoot = NativeMethods.GetAncestor(fg, NativeMethods.GA_ROOT);
                    uint fgPid;
                    NativeMethods.GetWindowThreadProcessId(fg, out fgPid);
                    if (fgRoot != officeHwnd && fgPid != officePid)
                    {
                        return;
                    }
                }

                IntPtr chromeHwnd;
                IntPtr renderHwnd;
                if (!FindTaskpaneWebViewWindows(officeHwnd, out chromeHwnd, out renderHwnd))
                {
                    Logger.Info("TryFocusTaskpaneWebView: no visible Chrome_WidgetWin_1 found for officeHwnd=0x" + officeHwnd.ToInt64().ToString("X"));
                    return;
                }

                IntPtr focusedHwnd;
                if (skipIfAlreadyFocused && IsFocusInsideTaskpane(officeTid, chromeHwnd, renderHwnd, out focusedHwnd))
                {
                    return;
                }

                // Primary: focus the actual focusable composer Edit element via UIA.
                // (Chrome_WidgetWin_1 and Chrome_RenderWidgetHostHWND are non-focusable panes in UIA
                // and calling SetFocus() on them throws InvalidOperationException.)
                try
                {
                    AutomationElement container = AutomationElement.FromHandle(chromeHwnd);
                    if (container != null)
                    {
                        AutomationElement composerEdit = FindComposerEditElement(container);
                        if (composerEdit != null)
                        {
                            composerEdit.SetFocus();
                            if (!IsFocusInsideTaskpane(officeTid, chromeHwnd, renderHwnd, out focusedHwnd))
                            {
                                Thread.Sleep(25);
                            }
                            if (IsFocusInsideTaskpane(officeTid, chromeHwnd, renderHwnd, out focusedHwnd))
                            {
                                Logger.Info(string.Format(
                                    "TryFocusTaskpaneWebView focused composer via UIA (chrome=0x{0:X}, focus=0x{1:X})",
                                    chromeHwnd.ToInt64(), focusedHwnd.ToInt64()
                                ));
                                return;
                            }
                            Logger.Info(string.Format(
                                "TryFocusTaskpaneWebView UIA Edit.SetFocus did not move Win32 focus (chrome=0x{0:X}, focus=0x{1:X})",
                                chromeHwnd.ToInt64(), focusedHwnd.ToInt64()
                            ));
                        }
                        else
                        {
                            Logger.Info("TryFocusTaskpaneWebView: composer Edit not found under chrome=0x" + chromeHwnd.ToInt64().ToString("X"));
                        }
                    }
                }
                catch (Exception ex)
                {
                    Logger.Error("TryFocusTaskpaneWebView UIA Edit.SetFocus failed: " + ex.Message);
                }

                // Fallback: Win32 AttachThreadInput + SetFocus on the WebView2 HWND directly.
                if (TryWin32FocusHwnd(officeHwnd, chromeHwnd, officeTid, chromeHwnd, renderHwnd))
                {
                    Logger.Info("TryFocusTaskpaneWebView focused Chrome_WidgetWin_1 via Win32 fallback (0x" + chromeHwnd.ToInt64().ToString("X") + ")");
                    return;
                }
                if (renderHwnd != IntPtr.Zero && TryWin32FocusHwnd(officeHwnd, renderHwnd, officeTid, chromeHwnd, renderHwnd))
                {
                    Logger.Info("TryFocusTaskpaneWebView focused Chrome_RenderWidgetHostHWND via Win32 fallback (0x" + renderHwnd.ToInt64().ToString("X") + ")");
                }
            }
            catch (Exception ex)
            {
                Logger.Error("TryFocusTaskpaneWebView failed: " + ex.Message);
            }
        }

        private void OnWindowClosed(object sender, EventArgs e)
        {
            _shuttingDown = true;
            _antiOverlapTimer.Stop();
            _gestureSettleTimer.Stop();
            _gestureExpireTimer.Stop();
            _watchTimer.Stop();

            if (_activeSseRequest != null)
            {
                try { _activeSseRequest.Abort(); } catch { }
            }
            if (_mouseHook != IntPtr.Zero)
            {
                NativeMethods.UnhookWindowsHookEx(_mouseHook);
                _mouseHook = IntPtr.Zero;
            }
            Logger.Info("BubbleWindow exited cleanly.");
        }
    }

    public static class Program
    {
        private static Mutex _singleInstanceMutex;

        [STAThread]
        public static void Main(string[] args)
        {
            bool createdNew;
            _singleInstanceMutex = new Mutex(true, @"Local\GeminiOfficeBubbleSingleton", out createdNew);
            if (!createdNew)
            {
                return;
            }

            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
                ServicePointManager.DefaultConnectionLimit = 16;
            }
            catch
            {
                // ignore on older runtimes
            }

            string hubUrl = Environment.GetEnvironmentVariable("GEMINI_OFFICE_HUB_URL");
            if (string.IsNullOrEmpty(hubUrl))
            {
                hubUrl = "https://localhost:3443";
            }

            Application app = new Application();
            app.ShutdownMode = ShutdownMode.OnExplicitShutdown;

            BubbleWindow win = new BubbleWindow(hubUrl);
            // Force HWND creation while keeping window hidden until text is selected
            WindowInteropHelper helper = new WindowInteropHelper(win);
            helper.EnsureHandle();

            app.Run();

            GC.KeepAlive(_singleInstanceMutex);
        }
    }
}
