// ============================================================================
// MapStitcher.cs — 游戏画面地图拼接工具（单文件版）
//
// 原理：定时抓取游戏窗口画面 -> 裁掉遮罩区(人物/队伍/HUD) -> 在已拼大画布上
//       搜索最佳偏移(重叠区逐像素 RGB 容差比对) -> 拼入画布 -> 导出 PNG。
//       不读游戏内存、不改游戏，纯屏幕像素拼接。参考 VBA-mapmod 的拼接逻辑。
//
// 编译：见 build.bat（.NET Framework 4.x 的 csc）
//       自检：MapStitcher.exe --selftest  （结果写入 selftest_result.txt）
// ============================================================================
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace MapStitcher
{
    // =======================================================================
    //  Win32
    // =======================================================================
    internal static class Native
    {
        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc cb, IntPtr lp);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
        [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] public static extern bool GetClientRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] public static extern bool ClientToScreen(IntPtr h, ref POINT p);
        [DllImport("user32.dll")] public static extern bool AdjustWindowRectEx(ref RECT r, uint style, bool menu, uint exStyle);
        [DllImport("user32.dll")] public static extern IntPtr SetWindowLong(IntPtr h, int index, int dwNewLong);
        [DllImport("user32.dll")] public static extern int GetWindowLong(IntPtr h, int index);
        // 只读查询按键当前是否按下：不装钩子、不拦截、不改变任何程序的按键行为
        [DllImport("user32.dll")] public static extern short GetAsyncKeyState(int vKey);
        [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
        [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
        [DllImport("user32.dll", SetLastError = true)] public static extern bool SetWindowPos(
            IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        // 分层窗口（真正的逐像素半透明，用于橙色20%框）
        [DllImport("user32.dll", SetLastError = true)] public static extern bool UpdateLayeredWindow(
            IntPtr hWnd, IntPtr hdcDst, ref POINT pptDst, ref SIZE psize,
            IntPtr hdcSrc, ref POINT pptSrc, uint crKey, ref BLENDFUNCTION blend, uint flags);
        [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr h);
        [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
        [DllImport("gdi32.dll")] public static extern IntPtr CreateCompatibleDC(IntPtr dc);
        [DllImport("gdi32.dll")] public static extern bool DeleteDC(IntPtr dc);
        [DllImport("gdi32.dll")] public static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
        [DllImport("gdi32.dll")] public static extern bool DeleteObject(IntPtr obj);

        // 稀疏取色 / 整帧抓屏（BitBlt 到 24bpp DIB，省掉 GDI+ 的 Bitmap 中转）
        [DllImport("gdi32.dll")] public static extern uint GetPixel(IntPtr dc, int x, int y);
        [DllImport("gdi32.dll")] public static extern bool BitBlt(IntPtr dcDst, int xDst, int yDst,
            int w, int h, IntPtr dcSrc, int xSrc, int ySrc, uint rop);
        [DllImport("gdi32.dll")] public static extern bool GdiFlush();
        [DllImport("gdi32.dll")] public static extern IntPtr CreateDIBSection(IntPtr dc, ref BITMAPINFO pbmi,
            uint usage, out IntPtr bits, IntPtr section, uint offset);

        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFOHEADER
        {
            public uint biSize;
            public int biWidth, biHeight;
            public ushort biPlanes, biBitCount;
            public uint biCompression, biSizeImage;
            public int biXPelsPerMeter, biYPelsPerMeter;
            public uint biClrUsed, biClrImportant;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFO { public BITMAPINFOHEADER h; public uint color; }

        public const uint SRCCOPY = 0x00CC0020;
        public const uint DIB_RGB_COLORS = 0;

        [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
        [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; public POINT(int x, int y) { X = x; Y = y; } }
        [StructLayout(LayoutKind.Sequential)] public struct SIZE { public int CX, CY; public SIZE(int w, int h) { CX = w; CY = h; } }
        [StructLayout(LayoutKind.Sequential, Pack = 1)] public struct BLENDFUNCTION
        {
            public byte BlendOp, BlendFlags, SourceConstantAlpha, AlphaFormat;
        }

        public const int GWL_EXSTYLE = -20;
        public const int WS_EX_TRANSPARENT = 0x00000020;
        public const int WS_EX_LAYERED = 0x00080000;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int SW_HIDE = 0;
        public const int SW_SHOWNOACTIVATE = 4;
        public const uint ULW_ALPHA = 0x00000002;
        public const byte AC_SRC_OVER = 0;
        public const byte AC_SRC_ALPHA = 1;
        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOZORDER = 0x0004;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_FRAMECHANGED = 0x0020;

        // 系统标准标题栏高度（含边框，按当前 DPI）：临时窗口 1000×800 客户区 → 窗口比客户区高出的顶部像素
        public static int SystemCaptionHeight()
        {
            RECT r = new RECT();
            r.Right = 1000; r.Bottom = 800;
            AdjustWindowRectEx(ref r, 0x00CF0000, false, 0);   // WS_OVERLAPPEDWINDOW
            int h = -r.Top;
            return h > 0 ? h : 31;
        }

        // 目标窗口客户区在屏幕上的矩形（= 采集区/覆盖层的基准）。
        // 注意：无边框/自绘标题栏的窗口（不少游戏客户端如此）GetClientRect 会把标题栏也算进客户区，
        // 此时按系统标准标题栏高度把顶部扣掉，避免采集红框把标题栏圈进去。全屏窗口不扣。
        public static Rectangle GetClientScreenRect(IntPtr h)
        {
            RECT cr;
            if (!GetClientRect(h, out cr)) return Rectangle.Empty;
            POINT p = new POINT(0, 0);
            ClientToScreen(h, ref p);
            int w = cr.Right - cr.Left, hh = cr.Bottom - cr.Top;
            int left = p.X, top = p.Y;

            RECT wr;
            if (GetWindowRect(h, out wr))
            {
                int capH = SystemCaptionHeight();
                int nonClientTop = p.Y - wr.Top;     // 系统已扣掉的标题栏高度（标准窗口 ≈ capH，无边框 ≈ 0）
                bool fullscreen = false;
                try
                {
                    Rectangle sb = Screen.FromHandle(h).Bounds;
                    fullscreen = wr.Left <= sb.Left + 1 && wr.Top <= sb.Top + 1 &&
                                 wr.Right >= sb.Right - 1 && wr.Bottom >= sb.Bottom - 1;
                }
                catch { }
                // 系统没扣（或几乎没扣）标题栏 → 自绘标题栏在客户区里，减掉上部标题高度
                if (!fullscreen && nonClientTop < capH / 2)
                {
                    int cut = capH - Math.Max(0, nonClientTop);
                    if (cut > 0 && hh - cut > 16) { top += cut; hh -= cut; }
                }
            }
            return new Rectangle(left, top, w, hh);
        }
    }

    // =======================================================================
    //  手柄输入（XInput，只读轮询：不注入、不拦截）
    // =======================================================================
    internal static class XInput
    {
        [StructLayout(LayoutKind.Sequential)]
        public struct GAMEPAD
        {
            public ushort wButtons;
            public byte bLeftTrigger, bRightTrigger;
            public short sThumbLX, sThumbLY, sThumbRX, sThumbRY;
        }
        [StructLayout(LayoutKind.Sequential)]
        public struct STATE
        {
            public uint dwPacketNumber;
            public GAMEPAD Gamepad;
        }

        [DllImport("xinput1_4.dll", EntryPoint = "XInputGetState")]
        private static extern int XI14(int idx, ref STATE st);
        [DllImport("xinput9_1_0.dll", EntryPoint = "XInputGetState")]
        private static extern int XI910(int idx, ref STATE st);

        private static int api = 0;     // 0=未探测 1=xinput1_4 2=xinput9_1_0 -1=本机没有

        public static bool TryGetState(out STATE st)
        {
            st = new STATE();
            if (api < 0) return false;
            if (api == 0)
            {
                try { XI14(0, ref st); api = 1; }
                catch (DllNotFoundException) { api = 2; }
                catch (EntryPointNotFoundException) { api = 2; }
                catch { api = -1; return false; }
            }
            try
            {
                int r = api == 1 ? XI14(0, ref st) : XI910(0, ref st);
                return r == 0;
            }
            catch { api = -1; return false; }
        }
    }

    // =======================================================================
    //  窗口枚举 + 抓屏
    // =======================================================================
    internal class WindowInfo
    {
        public IntPtr Handle;
        public string Title;
        public string ClassName;
        public override string ToString()
        {
            string t = Title;
            if (t.Length > 44) t = t.Substring(0, 44) + "...";
            return t + "   [" + ClassName + "]";
        }
    }

    internal static class WindowUtil
    {
        public static List<WindowInfo> ListWindows()
        {
            List<WindowInfo> list = new List<WindowInfo>();
            Native.EnumWindows(delegate(IntPtr h, IntPtr lp)
            {
                if (!Native.IsWindowVisible(h)) return true;
                StringBuilder sb = new StringBuilder(512);
                Native.GetWindowText(h, sb, sb.Capacity);
                string title = sb.ToString();
                if (title.Length == 0) return true;
                if (title.IndexOf("MapStitcher") >= 0) return true;
                Native.RECT r;
                if (!Native.GetWindowRect(h, out r)) return true;
                if (r.Right - r.Left < 80 || r.Bottom - r.Top < 60) return true;
                StringBuilder cn = new StringBuilder(256);
                Native.GetClassName(h, cn, cn.Capacity);
                WindowInfo wi = new WindowInfo();
                wi.Handle = h; wi.Title = title; wi.ClassName = cn.ToString();
                list.Add(wi);
                return true;
            }, IntPtr.Zero);
            list.Sort(delegate(WindowInfo a, WindowInfo b) { return string.Compare(a.Title, b.Title, true); });
            return list;
        }

        public static Bitmap GrabScreen(int x, int y, int w, int h)
        {
            Bitmap bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.CopyFromScreen(x, y, 0, 0, new Size(w, h), CopyPixelOperation.SourceCopy);
            }
            return bmp;
        }

        // Bitmap(任意格式) -> RGB byte[]，每行3字节紧密排列
        public static byte[] BitmapToRgb(Bitmap src, out int w, out int h)
        {
            w = src.Width; h = src.Height;
            Bitmap bmp = src.PixelFormat == PixelFormat.Format24bppRgb
                ? src : src.Clone(new Rectangle(0, 0, w, h), PixelFormat.Format24bppRgb);
            byte[] rgb = new byte[w * h * 3];
            BitmapData bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            int stride = bd.Stride;
            byte[] row = new byte[stride];
            for (int y = 0; y < h; y++)
            {
                Marshal.Copy(bd.Scan0 + y * stride, row, 0, stride);
                Array.Copy(row, 0, rgb, y * w * 3, w * 3);
            }
            bmp.UnlockBits(bd);
            if (!object.ReferenceEquals(bmp, src)) bmp.Dispose();
            return rgb;
        }

        public static Bitmap RgbToBitmap(byte[] rgb, int w, int h)
        {
            Bitmap bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb);
            BitmapData bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            int stride = bd.Stride;
            byte[] row = new byte[stride];
            for (int y = 0; y < h; y++)
            {
                Array.Copy(rgb, y * w * 3, row, 0, w * 3);
                Marshal.Copy(row, 0, bd.Scan0 + y * stride, stride);
            }
            bmp.UnlockBits(bd);
            return bmp;
        }
    }

    // =======================================================================
    //  抓屏：整帧一次 BitBlt 到 24bpp DIB / 稀疏逐点取色
    // =======================================================================
    internal static class ScreenGrab
    {
        // 整帧抓屏：一次 BitBlt（比 CopyFromScreen + Clone + LockBits 省一半以上开销）
        // 失败返回 null，调用方自行回退。
        public static byte[] GrabRgb(int x, int y, int w, int h, out int ow, out int oh)
        {
            ow = w; oh = h;
            if (w <= 0 || h <= 0) return null;
            IntPtr screen = Native.GetDC(IntPtr.Zero);
            if (screen == IntPtr.Zero) return null;
            IntPtr mem = IntPtr.Zero, hbmp = IntPtr.Zero, old = IntPtr.Zero;
            try
            {
                Native.BITMAPINFO bi = new Native.BITMAPINFO();
                bi.h.biSize = (uint)Marshal.SizeOf(typeof(Native.BITMAPINFOHEADER));
                bi.h.biWidth = w;
                bi.h.biHeight = -h;                 // 负数 = 自上而下，省得翻转
                bi.h.biPlanes = 1;
                bi.h.biBitCount = 24;
                bi.h.biCompression = 0;             // BI_RGB
                IntPtr bits;
                hbmp = Native.CreateDIBSection(screen, ref bi, Native.DIB_RGB_COLORS, out bits, IntPtr.Zero, 0);
                if (hbmp == IntPtr.Zero) return null;
                mem = Native.CreateCompatibleDC(screen);
                if (mem == IntPtr.Zero) return null;
                old = Native.SelectObject(mem, hbmp);
                if (!Native.BitBlt(mem, 0, 0, w, h, screen, x, y, Native.SRCCOPY)) return null;
                Native.GdiFlush();

                int stride = ((w * 3 + 3) / 4) * 4;
                byte[] rgb = new byte[w * h * 3];
                if (stride == w * 3)
                {
                    Marshal.Copy(bits, rgb, 0, rgb.Length);
                }
                else
                {
                    byte[] row = new byte[stride];
                    for (int yy = 0; yy < h; yy++)
                    {
                        Marshal.Copy(new IntPtr(bits.ToInt64() + (long)yy * stride), row, 0, stride);
                        Buffer.BlockCopy(row, 0, rgb, yy * w * 3, w * 3);
                    }
                }
                return rgb;
            }
            catch { return null; }
            finally
            {
                if (mem != IntPtr.Zero && old != IntPtr.Zero) Native.SelectObject(mem, old);
                if (hbmp != IntPtr.Zero) Native.DeleteObject(hbmp);
                if (mem != IntPtr.Zero) Native.DeleteDC(mem);
                Native.ReleaseDC(IntPtr.Zero, screen);
            }
        }
    }

    // =======================================================================
    //  帧数据源：引擎只跟它打交道，不关心像素是整帧来的还是逐点取的
    // =======================================================================
    internal interface IFrameSource
    {
        int Width { get; }
        int Height { get; }
        // 按帧内坐标批量取色，rgb 每点 3 字节（顺序与输入一致）
        void Sample(int[] fx, int[] fy, int count, byte[] rgb);
        // 整帧像素（用于首帧建画布 / 命中后导入画布）
        byte[] GrabFull(out int w, out int h);
    }

    // 内存帧（自检 / 基准测试用）
    internal class ArrayFrameSource : IFrameSource
    {
        private byte[] data;
        private int w, h;
        public ArrayFrameSource(byte[] rgb, int width, int height) { data = rgb; w = width; h = height; }
        public int Width { get { return w; } }
        public int Height { get { return h; } }
        public void Sample(int[] fx, int[] fy, int count, byte[] rgb)
        {
            for (int i = 0; i < count; i++)
            {
                int fi = (fy[i] * w + fx[i]) * 3, o = i * 3;
                rgb[o] = data[fi]; rgb[o + 1] = data[fi + 1]; rgb[o + 2] = data[fi + 2];
            }
        }
        public byte[] GrabFull(out int ow, out int oh) { ow = w; oh = h; return data; }
    }

    // 屏幕帧：优先"只抓探针"，本机逐点取色太慢时自动退回"整帧一次抓"（UseSparse=false）
    internal class ScreenFrameSource : IFrameSource
    {
        private int bx, by, w, h;
        public bool UseSparse = true;
        private byte[] fullBuf;
        private int fullW, fullH;

        public ScreenFrameSource(int screenX, int screenY, int width, int height)
        {
            bx = screenX; by = screenY; w = width; h = height;
        }

        public int Width { get { return w; } }
        public int Height { get { return h; } }

        // 估算"逐点取色"是否比"整帧一次抓"划算：探针总采点耗时应控制在 8ms 内
        public static bool CalibrateSparse(int probeTotal)
        {
            IntPtr dc = Native.GetDC(IntPtr.Zero);
            if (dc == IntPtr.Zero) return false;
            try
            {
                Native.GetPixel(dc, 3, 3);                  // 预热
                long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
                for (int i = 0; i < 4; i++) Native.GetPixel(dc, 6 + i * 11, 6 + i * 7);
                long dt = System.Diagnostics.Stopwatch.GetTimestamp() - t0;
                double perReadMs = dt * 1000.0 / System.Diagnostics.Stopwatch.Frequency / 4.0;
                return perReadMs * Math.Max(1, probeTotal) <= 8.0;
            }
            catch { return false; }
            finally { Native.ReleaseDC(IntPtr.Zero, dc); }
        }

        public void Sample(int[] fx, int[] fy, int count, byte[] rgb)
        {
            if (!UseSparse)
            {
                if (fullBuf == null || fullW != w || fullH != h) EnsureFull();
                if (fullBuf != null)
                {
                    for (int i = 0; i < count; i++)
                    {
                        int fi = (fy[i] * w + fx[i]) * 3, o = i * 3;
                        rgb[o] = fullBuf[fi]; rgb[o + 1] = fullBuf[fi + 1]; rgb[o + 2] = fullBuf[fi + 2];
                    }
                    return;
                }
            }

            IntPtr dc = Native.GetDC(IntPtr.Zero);
            if (dc == IntPtr.Zero) { for (int i = 0; i < count * 3; i++) rgb[i] = 0; return; }
            try
            {
                for (int i = 0; i < count; i++)
                {
                    uint c = Native.GetPixel(dc, bx + fx[i], by + fy[i]);
                    int o = i * 3;
                    if (c == 0xFFFFFFFFu) { rgb[o] = 0; rgb[o + 1] = 0; rgb[o + 2] = 0; continue; }
                    rgb[o] = (byte)(c & 0xFF);
                    rgb[o + 1] = (byte)((c >> 8) & 0xFF);
                    rgb[o + 2] = (byte)((c >> 16) & 0xFF);
                }
            }
            finally { Native.ReleaseDC(IntPtr.Zero, dc); }
        }

        private void EnsureFull()
        {
            int gw, gh;
            fullBuf = ScreenGrab.GrabRgb(bx, by, w, h, out gw, out gh);
            fullW = gw; fullH = gh;
        }

        public byte[] GrabFull(out int ow, out int oh)
        {
            ow = w; oh = h;
            // 整帧模式下 Sample 已经把这一帧抓下来了，别再抓一次
            if (!UseSparse && fullBuf != null && fullW == w && fullH == h) return fullBuf;
            byte[] rgb = ScreenGrab.GrabRgb(bx, by, w, h, out ow, out oh);
            if (rgb != null) return rgb;
            // 兜底：GDI+ 通道
            try
            {
                using (Bitmap bmp = WindowUtil.GrabScreen(bx, by, w, h))
                {
                    int bw, bh;
                    byte[] alt = WindowUtil.BitmapToRgb(bmp, out bw, out bh);
                    ow = bw; oh = bh;
                    return alt;
                }
            }
            catch { return null; }
        }
    }

    // =======================================================================
    //  数据结构
    // =======================================================================
    internal class MaskRect
    {
        public int X, Y, W, H;
        public string Name;
        public int Uid;
        public bool Locked;      // true = 程序自动摆放的跟随遮罩，鼠标拖不动
        public MaskRect(int x, int y, int w, int h, string name, int uid)
        { X = x; Y = y; W = w; H = h; Name = name; Uid = uid; }
        public override string ToString() { return Name + "  X=" + X + " Y=" + Y + " W=" + W + " H=" + H; }
    }

    internal class StitchStats
    {
        public int FrameIndex;
        public bool Placed;
        public int DX, DY, PX, PY;
        public double Score;
        public int OverlapPx, ConflictPx;
        public int CanvasW, CanvasH;
        public int OriginX, OriginY;
        public string Reason = "";
        public int ViewX, ViewY, ViewW, ViewH;
        // 引擎内部耗时（毫秒）：粗搜索 / 细搜索 / 写画布
        public long CoarseMs, FineMs, WriteMs;
        // 探针搜索诊断
        public int Probes, Tested, FineTries;
        public int FineProbes, FineHits, FineTotal;
        public double FineRatio;
        public string GrabMode = "";
        public long FullGrabMs;
        public string ScanMode = "";
        // 整帧稠密微调：在细扫确认的落点基础上校准了多少像素、校准后与画布的稠密命中率
        public int RefineDX, RefineDY;
        public double RefineRatio;
        // 采样流水线耗时（毫秒）
        public long GrabMs, RgbMs, EngineMs, ExportMs, BitmapMs, TotalMs, WaitMs;
        public DateTime Stamp;
        public string Axis = "";
        // 本会话帧边缘实际裁掉的黑边宽度（像素）：首帧自动检测，四边分别计算
        public int TrimL, TrimR, TrimT, TrimB;
    }

    // =======================================================================
    //  拼接引擎（移植自已验证 99% 一致性的实现）
    // =======================================================================
    internal class Stitcher
    {
        public int ColorTol = 30;
        public int MaxOffset = 240;
        public int MinOverlap = 400;
        public double AllowedDiffPct = 5.0;
        // 粗扫随机探针数量（默认 10 个；另外固定加抓取区 4 个角 → N+4）
        public int ProbeCount = 10;
        // 细扫探针 = FineMultiple × ProbeCount（默认 50 倍）
        public int FineMultiple = 50;
        // 细扫命中比例达到该值即确认（默认 95%）
        public double FinePassRatio = 0.95;
        // 细扫至少需要多少有效探针，太少说明重叠区过小、结果不可信
        public int FineMinProbes = 24;

        private byte[] canvas;
        private byte[] covered;
        private ushort[] conflict;
        private int canvasW, canvasH;
        private int originX, originY;
        private int lastX = -1, lastY = -1;
        private int frameIndex = 0;
        private List<MaskRect> masks = new List<MaskRect>();
        public int LastExportX, LastExportY;
        private const int MARGIN = 128;
        // 已覆盖像素数 + 覆盖包围盒（增量维护，省掉每帧全画布扫描）
        private int coveredCount = 0;
        private int bbX0 = int.MaxValue, bbY0 = int.MaxValue, bbX1 = -1, bbY1 = -1;

        // 帧有效性（遮罩外=1）：遮罩不变时只建一次
        private byte[] valid;
        private int validW = -1, validH = -1, validMaskVer = -1;
        private int maskVer = 0;

        // 探针：前 coarseCount 个是粗扫（4 角 + ProbeCount），其余是细扫（FineMultiple×ProbeCount）
        private int[] pFX = new int[0], pFY = new int[0];
        private int coarseCount = 0;
        private byte[] pPix = new byte[0];
        private int probeFW = -1, probeFH = -1, probeR = -1, probeN = -1, probeMaskVer = -1;

        // 探针搜索：上次匹配主轴方向（1=X 优先, 2=Y 优先, 0=未知）及移动符号
        private int lastAxis = 0;
        private int lastSignX = 1, lastSignY = 1;
        // 上一次成功落位的步长（同轴同向连续走动时用来在周期纹理的平局里挑出真实位置）
        private int lastStepAbs = 0;
        // 4 个方向的「待扫描」标志：对应方向键/手柄按下时置 1，该方向匹配成功时置 0；为 0 的方向不再扫描。
        // 符号约定与画面位移同号：往左走 → 视野左移 → DX<0 → 左标志
        private volatile bool dirNeedUp, dirNeedDown, dirNeedLeft, dirNeedRight;
        // 版本号（V1.0.0.1 起，每次修改最末位 +1）：显示在窗口标题，build.bat 也读它来给 exe 文件名加版本号
        public const string AppVersion = "1.0.1";
        // 「存在水波」复选框（参数区下方）：水波晃动会让画面局部像素偏移 ±1px，只有勾上才启用近似拟合
        //（粗扫容许 1 个探针不符、±1 邻域校正爬坡、宽限拟合、落位稠密微调）；
        // 不勾 = 画面是静帧：粗扫探针必须全部严格一致 → 直接在候选点细扫 95% 确认，不做任何放宽/近似。
        public bool HasRipple = false;
        // 宽限（方向已明确、但画面有动态像素时用）：沿方向射线算完整细扫分，
        // 最高分 ≥ 对应轴的宽限阈值，且比 20px 外的次优高出 RelaxMargin 才采用（防 48px 周期纹理的假峰）。
        // 横/纵两个阈值由界面「横向拟合% / 纵向拟合%」分别设置（默认都是 90）：横向走动是真位移处掉分最多的方向。
        public double RelaxRatioX = 0.90;
        public double RelaxRatioY = 0.90;
        public double RelaxMargin = 0.04;
        public int RelaxMaxStep = 96;
        // 帧边缘兜底裁边的最小像素数：抓屏区贴到窗口边框时边缘会带纯黑线，不裁掉会在每个落位处留下一条黑缝，
        // 还会把边角粗扫探针带成"黑点"。实际裁多少由首帧自动检测（四边分别算，见 DetectTrim），
        // 每边至少裁 EdgeTrim 像素（检测到的黑边更宽就按检测值裁）。这几个像素不参与匹配也不写入画布。
        public int EdgeTrim = 2;
        // 首帧自动检测到的四边黑边宽度（0=没测到）
        private int trimL = 0, trimR = 0, trimT = 0, trimB = 0;
        // 实际生效的四边裁边宽度：至少 EdgeTrim
        public int TrimL { get { return Math.Max(EdgeTrim, trimL); } }
        public int TrimR { get { return Math.Max(EdgeTrim, trimR); } }
        public int TrimT { get { return Math.Max(EdgeTrim, trimT); } }
        public int TrimB { get { return Math.Max(EdgeTrim, trimB); } }
        // 落位稠密微调半径（像素）：细扫确认后，抓到整帧时用整帧像素对画布做稠密比对，
        // 在这个半径内把整数偏移校准到与画布内容逐像素一致（修正 1~3px 的横向落位漂移）。
        public int RefineRadius = 6;
        // 某个偏移该用哪个阈值：横向偏移占优（|dx| ≥ |dy| 且 dx≠0）用横向阈值，其余（纵向/斜向偏纵）用纵向阈值
        private double RelaxRatioFor(int dx, int dy)
        {
            return (dx != 0 && Math.Abs(dx) >= Math.Abs(dy)) ? RelaxRatioX : RelaxRatioY;
        }
        // 每次粗扫最多测试 480×480 个候选位置
        private const int MAX_COARSE_TESTS = 480 * 480;

        // 只置 1，不清别的方向：按下某方向就把该方向标志置 1，反方向/垂直方向保持原样（不置 0）。
        // 方向标志只在「该方向的位移匹配成功、合并进画布」时由引擎置 0（见 Place）。
        // 键一直按着时界面轮询每 15ms 会把该方向再置回 1 → 按住走就持续扫这个方向；
        // 松手后标志停在 1，直到这个方向被匹配到一次才归 0。4 个方向都是 1 时扫描整个平面（切比雪夫距离由近及远）。
        public void MarkDirectionPressed(int dx, int dy)
        {
            if (dx < 0) dirNeedLeft = true; else if (dx > 0) dirNeedRight = true;
            if (dy < 0) dirNeedUp = true; else if (dy > 0) dirNeedDown = true;
        }
        // 兼容旧调用（自检 / 以前传提示向量的地方）。注意：这里不再改 4 个待扫描标志——
        // 扫描标志只由 MarkDirectionPressed（按键按下）与 Place（位移合并入画布）两处置位/清零。
        public void SetInputDirection(int dx, int dy) { }
        public void ClearDirectionFlags() { dirNeedUp = dirNeedDown = dirNeedLeft = dirNeedRight = false; }
        public bool DirNeedUp { get { return dirNeedUp; } }
        public bool DirNeedDown { get { return dirNeedDown; } }
        public bool DirNeedLeft { get { return dirNeedLeft; } }
        public bool DirNeedRight { get { return dirNeedRight; } }
        public string PendingDirText()
        {
            string s = (dirNeedLeft ? "←" : "") + (dirNeedRight ? "→" : "") + (dirNeedUp ? "↑" : "") + (dirNeedDown ? "↓" : "");
            return s.Length == 0 ? "无" : s;
        }

        public void Reset()
        {
            canvas = null; covered = null; conflict = null;
            originX = originY = 0; lastX = lastY = -1; frameIndex = 0;
            LastExportX = LastExportY = 0;
            lastAxis = 0; lastSignX = 1; lastSignY = 1; lastStepAbs = 0;
            trimL = trimR = trimT = trimB = 0;   // 下次采集首帧重新检测黑边
            ClearDirectionFlags();
            coveredCount = 0;
            bbX0 = bbY0 = int.MaxValue; bbX1 = bbY1 = -1;
        }

        public void SetMasks(List<MaskRect> list)
        {
            masks = new List<MaskRect>(list);
            maskVer++;
        }

        public byte[] GetCanvas() { return canvas; }
        public int CanvasWidth { get { return canvasW; } }
        public int CanvasHeight { get { return canvasH; } }
        public int OriginX { get { return originX; } }
        public int OriginY { get { return originY; } }
        public bool HasCanvas { get { return canvas != null; } }
        public int CoveredCount { get { return coveredCount; } }
        // 一次采样要取多少点：粗扫 (N+4) + 细扫 (50N)
        public int ProbeTotal { get { return Math.Max(1, ProbeCount) + 4 + FineMultiple * Math.Max(1, ProbeCount); } }

        // 有效像素掩码（遮罩区置 0），只在遮罩/尺寸/裁边变化时重建
        private int vTrimL = -1, vTrimR = -1, vTrimT = -1, vTrimB = -1;
        private void EnsureValid(int fw, int fh)
        {
            int tl = TrimL, tr = TrimR, tt = TrimT, tb = TrimB;
            if (valid != null && validW == fw && validH == fh && validMaskVer == maskVer
                && vTrimL == tl && vTrimR == tr && vTrimT == tt && vTrimB == tb) return;
            valid = new byte[fw * fh];
            for (int i = 0; i < valid.Length; i++) valid[i] = 1;
            // 裁掉帧边缘（窗口边框黑线），不参与匹配也不写入画布（四边各自裁各自的宽度）
            if ((tl > 0 || tr > 0 || tt > 0 || tb > 0) && fw > tl + tr + 8 && fh > tt + tb + 8)
            {
                for (int y = 0; y < fh; y++)
                {
                    bool edgeRow = y < tt || y >= fh - tb;
                    if (edgeRow) { for (int x = 0; x < fw; x++) valid[y * fw + x] = 0; }
                    else
                    {
                        for (int x = 0; x < tl; x++) valid[y * fw + x] = 0;
                        for (int x = 0; x < tr; x++) valid[y * fw + fw - 1 - x] = 0;
                    }
                }
            }
            for (int m = 0; m < masks.Count; m++)
            {
                MaskRect mk = masks[m];
                int x0 = Math.Max(0, mk.X), y0 = Math.Max(0, mk.Y);
                int x1 = Math.Min(fw, mk.X + mk.W), y1 = Math.Min(fh, mk.Y + mk.H);
                for (int y = y0; y < y1; y++)
                    for (int x = x0; x < x1; x++) valid[y * fw + x] = 0;
            }
            validW = fw; validH = fh; validMaskVer = maskVer;
            vTrimL = tl; vTrimR = tr; vTrimT = tt; vTrimB = tb;
        }

        // 从首帧像素自动检测四边的窗口边框黑线宽度：从最外缘向内，连续的「整条线 ≥96% 像素为近黑（RGB 和 ≤60）」
        // 就算黑边，最多 24 像素。采集区靠窗口哪一边，黑边就出现在哪一边、宽度也随窗口边框而定，所以四边分别测。
        // 检测不到就记 0（仍按 EdgeTrim 兜底裁 2 像素）。
        private void DetectTrim(byte[] frame, int fw, int fh)
        {
            if (frame == null) return;
            int maxT = Math.Min(24, Math.Min(fw, fh) / 8);
            trimL = DetectEdge(frame, fw, fh, 0, maxT);
            trimR = DetectEdge(frame, fw, fh, 1, maxT);
            trimT = DetectEdge(frame, fw, fh, 2, maxT);
            trimB = DetectEdge(frame, fw, fh, 3, maxT);
        }
        // side: 0=左 1=右 2=上 3=下；返回从该边起的连续黑线数
        private static int DetectEdge(byte[] frame, int fw, int fh, int side, int maxT)
        {
            int n = 0;
            while (n < maxT)
            {
                int black = 0, total;
                if (side == 0 || side == 1)
                {
                    int x = side == 0 ? n : fw - 1 - n;
                    total = fh;
                    for (int y = 0; y < fh; y++)
                    {
                        int i = (y * fw + x) * 3;
                        if (frame[i] + frame[i + 1] + frame[i + 2] <= 60) black++;
                    }
                }
                else
                {
                    int y = side == 2 ? n : fh - 1 - n;
                    total = fw;
                    int row = y * fw;
                    for (int x = 0; x < fw; x++)
                    {
                        int i = (row + x) * 3;
                        if (frame[i] + frame[i + 1] + frame[i + 2] <= 60) black++;
                    }
                }
                if (total <= 0 || black * 100 < total * 96) break;
                n++;
            }
            return n;
        }

        public StitchStats AddFrame(IFrameSource src)
        {
            StitchStats st = new StitchStats();
            st.FrameIndex = frameIndex++;
            if (src == null || src.Width <= 0 || src.Height <= 0) { st.Reason = "空帧"; return st; }
            int fw = src.Width, fh = src.Height;
            EnsureValid(fw, fh);

            if (canvas == null)
            {
                // 首帧没有可比较的内容，直接整帧抓一次建画布
                System.Diagnostics.Stopwatch sg = System.Diagnostics.Stopwatch.StartNew();
                int gw, gh;
                byte[] frame = src.GrabFull(out gw, out gh);
                st.GrabMs = sg.ElapsedMilliseconds;
                if (frame == null || gw != fw || gh != fh) { st.Reason = "首帧抓屏失败"; return st; }
                // 首帧整帧像素里自动检测窗口边框黑线：采集区贴到窗口哪一边，哪一边就有黑边，四边分别量宽度
                DetectTrim(frame, fw, fh);
                EnsureValid(fw, fh);   // 用检测到的四边裁边宽度重建有效掩码
                InitCanvas(frame, valid, fw, fh, st);
            }
            else Place(src, fw, fh, st);

            // 未匹配帧：视野仍停在上一成功落位处，保证红框连续跟随，不跳回 (0,0)
            if (!st.Placed) { st.PX = lastX < 0 ? 0 : lastX; st.PY = lastY < 0 ? 0 : lastY; }
            st.CanvasW = canvasW; st.CanvasH = canvasH;
            st.OriginX = originX; st.OriginY = originY;
            st.ViewW = fw; st.ViewH = fh;
            st.ViewX = st.PX; st.ViewY = st.PY;
            st.TrimL = TrimL; st.TrimR = TrimR; st.TrimT = TrimT; st.TrimB = TrimB;
            return st;
        }

        // 兼容旧调用（自检 / 基准测试走内存帧）
        public StitchStats AddFrame(byte[] frame, int fw, int fh)
        {
            if (frame == null || fw <= 0 || fh <= 0)
            {
                StitchStats st0 = new StitchStats();
                st0.FrameIndex = frameIndex++;
                st0.Reason = "空帧";
                return st0;
            }
            return AddFrame(new ArrayFrameSource(frame, fw, fh));
        }

        private void InitCanvas(byte[] frame, byte[] valid, int fw, int fh, StitchStats st)
        {
            canvasW = fw + 2 * MARGIN; canvasH = fh + 2 * MARGIN;
            canvas = new byte[canvasW * canvasH * 3];
            covered = new byte[canvasW * canvasH];
            conflict = new ushort[canvasW * canvasH];
            originX = -MARGIN; originY = -MARGIN;
            int px = MARGIN, py = MARGIN;
            Write(px, py, frame, valid, fw, fh);
            lastX = px; lastY = py;
            st.Placed = true; st.DX = 0; st.DY = 0; st.PX = px; st.PY = py;
            st.Score = 1.0; st.Reason = "首帧落位";
            int n = 0; for (int i = 0; i < valid.Length; i++) n += valid[i];
            st.OverlapPx = n;
        }
        // ---------- 探针 ----------
        // 粗扫：抓取区 4 角 + N 个随机点（落在"距边 R+2 的安全区"，任何候选偏移下都还在重叠区内）
        // 细扫：50N 个分层撒点，覆盖整个画面，用来确认 95% 命中
        private static void AddProbePoint(List<int> xs, List<int> ys, int fx, int fy, int fw, int fh, byte[] validArr)
        {
            if (fx < 0 || fy < 0 || fx >= fw || fy >= fh) return;
            if (validArr[fy * fw + fx] == 0) return;              // 遮罩区不取探针
            for (int i = 0; i < xs.Count; i++)
                if (xs[i] == fx && ys[i] == fy) return;           // 去重（点数不多，线性查足够）
            xs.Add(fx); ys.Add(fy);
        }

        private void EnsureProbes(int fw, int fh, int R)
        {
            int want = Math.Max(1, ProbeCount);
            int fineWant = Math.Max(want, FineMultiple * want);
            if (pFX.Length > 0 && probeFW == fw && probeFH == fh && probeR == R
                && probeN == want && probeMaskVer == maskVer) return;

            List<int> xs = new List<int>();
            List<int> ys = new List<int>();

            // 1) 粗扫：4 个角（大偏移时可能被裁到重叠区外，covered=0 处会自动跳过）
            AddProbePoint(xs, ys, 0, 0, fw, fh, valid);
            AddProbePoint(xs, ys, fw - 1, 0, fw, fh, valid);
            AddProbePoint(xs, ys, 0, fh - 1, fw, fh, valid);
            AddProbePoint(xs, ys, fw - 1, fh - 1, fw, fh, valid);

            // 2) 粗扫：安全区内随机 N 点
            int x0 = R + 2, y0 = R + 2, x1 = fw - R - 2, y1 = fh - R - 2;
            if (x1 <= x0) { x0 = 0; x1 = fw; }
            if (y1 <= y0) { y0 = 0; y1 = fh; }
            int sw = Math.Max(1, x1 - x0), sh = Math.Max(1, y1 - y0);
            uint seed = 0x9E3779B9u;
            int guard = 0;
            while (xs.Count < want + 4 && guard++ < want * 40 + 256)
            {
                seed = seed * 1664525u + 1013904223u;
                int fx = x0 + (int)(seed % (uint)sw);
                seed = seed * 1664525u + 1013904223u;
                int fy = y0 + (int)(seed % (uint)sh);
                AddProbePoint(xs, ys, fx, fy, fw, fh, valid);
            }
            // 安全区几乎全是遮罩时，退到整个抓取区里找有效点
            if (xs.Count < want + 4)
            {
                int step = Math.Max(1, (fw * fh) / Math.Max(1, want * 40));
                for (int fi = 0; fi < valid.Length && xs.Count < want + 4; fi += step)
                    if (valid[fi] != 0) AddProbePoint(xs, ys, fi % fw, fi / fw, fw, fh, valid);
            }
            coarseCount = xs.Count;

            // 3) 细扫：50N 个点铺满画面
            BuildFineProbes(xs, ys, fw, fh, fineWant);

            pFX = xs.ToArray(); pFY = ys.ToArray();
            pPix = new byte[pFX.Length * 3];
            probeFW = fw; probeFH = fh; probeR = R; probeN = want; probeMaskVer = maskVer;
        }

        // 细扫探针：先按网格分层各取 1 点（覆盖均匀），被遮罩挡住就换点，最后不够再随机补齐
        private void BuildFineProbes(List<int> xs, List<int> ys, int fw, int fh, int need)
        {
            if (need <= 0) return;
            int start = xs.Count;
            int m = 4;
            int aw = Math.Max(1, fw - 2 * m), ah = Math.Max(1, fh - 2 * m);
            double ar = (double)aw / Math.Max(1, ah);
            int cols = (int)Math.Ceiling(Math.Sqrt(need * ar));
            if (cols < 1) cols = 1;
            if (cols > aw) cols = aw;
            int rows = (int)Math.Ceiling((double)need / cols);
            uint seed = 0xC2B2AE35u;
            for (int r = 0; r < rows && xs.Count - start < need; r++)
            {
                int cy = m + (int)((long)ah * r / rows);
                int chh = m + (int)((long)ah * (r + 1) / rows) - cy;
                if (chh < 1) continue;
                for (int c = 0; c < cols && xs.Count - start < need; c++)
                {
                    int cx = m + (int)((long)aw * c / cols);
                    int cw = m + (int)((long)aw * (c + 1) / cols) - cx;
                    if (cw < 1) continue;
                    for (int a = 0; a < 4; a++)
                    {
                        seed = seed * 1664525u + 1013904223u;
                        int fx = cx + (int)(seed % (uint)cw);
                        seed = seed * 1664525u + 1013904223u;
                        int fy = cy + (int)(seed % (uint)chh);
                        if (valid[fy * fw + fx] == 0) continue;
                        xs.Add(fx); ys.Add(fy);
                        break;
                    }
                }
            }
            int guard = 0;
            while (xs.Count - start < need && guard++ < need * 40)
            {
                seed = seed * 1664525u + 1013904223u;
                int fx = m + (int)(seed % (uint)aw);
                seed = seed * 1664525u + 1013904223u;
                int fy = m + (int)(seed % (uint)ah);
                if (valid[fy * fw + fx] == 0) continue;
                xs.Add(fx); ys.Add(fy);
            }
        }

        private class SearchCtx
        {
            public int FW, FH, BX, BY, R;
            public int Tested, FineTries;
            public int MaxTested = MAX_COARSE_TESTS;
            public int AllowMiss;
            public string Mode = "";
            // 最终确认的落点与细扫结果
            public int Cx, Cy, FHits, FN;
            public double FRatio;
            // 被否掉的候选里最好的一次（用于日志）
            public double BestRatio;
            public int BestHits, BestN;
            public int BestDx, BestDy;
            public long FineTicks;
            // 沿射线扫描时保留“目前最好的通过候选”（不是第一个通过就停，见 Offer）
            public bool HaveSel;
            public int SelX, SelY, SelHits, SelN, SelDx, SelDy;
            public double SelRatio;
            public int Expect;   // 期望步长（同轴同向连续走动的上一步），0=没有先验
        }

        private static long TicksToMs(long ticks)
        {
            return ticks * 1000 / System.Diagnostics.Stopwatch.Frequency;
        }

        // 粗扫单个候选：只比 N+4 个探针像素，任何一个不符立即否决（多数候选第一个点就出局）
        private bool TestCoarse(SearchCtx c, int dx, int dy)
        {
            if (c.Tested >= c.MaxTested) return false;
            c.Tested++;
            int px = c.BX + dx, py = c.BY + dy;
            int n = 0, miss = 0;
            for (int i = 0; i < coarseCount; i++)
            {
                int cx = px + pFX[i], cy = py + pFY[i];
                if (cx < 0 || cy < 0 || cx >= canvasW || cy >= canvasH) continue;
                int ci = cy * canvasW + cx;
                if (covered[ci] == 0) continue;
                n++;
                int bi = ci * 3, pj = i * 3;
                bool ok = Math.Abs(canvas[bi] - pPix[pj]) <= ColorTol
                       && Math.Abs(canvas[bi + 1] - pPix[pj + 1]) <= ColorTol
                       && Math.Abs(canvas[bi + 2] - pPix[pj + 2]) <= ColorTol;
                if (!ok && ++miss > c.AllowMiss) return false;
            }
            return n >= 3 && miss <= c.AllowMiss;
        }

        // 细扫：50N 个探针点算命中比例（代价是几百次比较，与画面尺寸无关）
        private double FineRatio(int px, int py, out int hits, out int n)
        {
            hits = 0; n = 0;
            for (int i = coarseCount; i < pFX.Length; i++)
            {
                int cx = px + pFX[i], cy = py + pFY[i];
                if (cx < 0 || cy < 0 || cx >= canvasW || cy >= canvasH) continue;
                int ci = cy * canvasW + cx;
                if (covered[ci] == 0) continue;
                n++;
                int bi = ci * 3, pj = i * 3;
                if (Math.Abs(canvas[bi] - pPix[pj]) <= ColorTol
                    && Math.Abs(canvas[bi + 1] - pPix[pj + 1]) <= ColorTol
                    && Math.Abs(canvas[bi + 2] - pPix[pj + 2]) <= ColorTol) hits++;
            }
            return n == 0 ? 0.0 : (double)hits / n;
        }

        // 调试钩子：非 null 时把候选/爬坡过程写进去（发布版保持 null，零开销）
        public static StringBuilder Dbg;

        // 中门：抽 1/8 的细扫探针（约 60 点）先快速否决。弱纹理/周期纹理上粗扫会大量误命中，
        //      用一道 90% 的粗筛把假候选挡在完整细扫之外
        private bool MidGate(int px, int py)
        {
            int n = 0, hits = 0;
            for (int i = coarseCount; i < pFX.Length; i += 8)
            {
                int cx = px + pFX[i], cy = py + pFY[i];
                if (cx < 0 || cy < 0 || cx >= canvasW || cy >= canvasH) continue;
                int ci = cy * canvasW + cx;
                if (covered[ci] == 0) continue;
                n++;
                int bi = ci * 3, pj = i * 3;
                if (Math.Abs(canvas[bi] - pPix[pj]) <= ColorTol
                    && Math.Abs(canvas[bi + 1] - pPix[pj + 1]) <= ColorTol
                    && Math.Abs(canvas[bi + 2] - pPix[pj + 2]) <= ColorTol) hits++;
                // 已经不可能达到 90%（留 2 点余量），提前退出，避免全区扫时被大量假候选拖慢
                else if (n >= 10 && (n - hits) * 10 > n + 20) return false;
            }
            return n >= 12 && hits >= n * 0.9;
        }

        // ±1 像素邻域校正 + 细扫确认：从候选点向命中率严格更高的邻格爬坡，95% 即确认。
        // 「存在水波」没勾（静帧）时不爬坡：就在候选点直接算细扫命中率，严格 ≥95% 才算确认——
        // 邻域爬坡是为水波晃动做的近似，静帧下它只会把落点从真位置拉偏 1~2px。
        private bool Confirm(SearchCtx c, int px, int py,
                             out int outX, out int outY, out int outHits, out int outN, out double outRatio)
        {
            int bx = px, by = py, bh, bn;
            double br = FineRatio(px, py, out bh, out bn);
            c.FineTries++;
            if (Dbg != null) Dbg.Append("C(" + px + "," + py + ")=" + (br * 100).ToString("F1") + "%[" + bh + "/" + bn + "]");
            if (!HasRipple)
            {
                outX = bx; outY = by; outHits = bh; outN = bn; outRatio = br;
                if (Dbg != null) Dbg.Append("->(" + bx + "," + by + ")=" + (br * 100).ToString("F1") + "% "
                    + (br >= FinePassRatio && bn >= FineMinProbes ? "OK(严格) " : "NO "));
                return br >= FinePassRatio && bn >= FineMinProbes;
            }
            for (int iter = 0; iter < 8; iter++)
            {
                int nx = bx, ny = by, nh = bh, nn = bn;
                double nr = br;
                for (int oy = -1; oy <= 1; oy++)
                    for (int ox = -1; ox <= 1; ox++)
                    {
                        if (ox == 0 && oy == 0) continue;
                        int h, n;
                        double r = FineRatio(bx + ox, by + oy, out h, out n);
                        c.FineTries++;
                        if (n < 3) continue;
                        if (r > nr + 0.0001) { nr = r; nx = bx + ox; ny = by + oy; nh = h; nn = n; }
                    }
                if (nx == bx && ny == by) break;   // 已到局部最高点
                bx = nx; by = ny; br = nr; bh = nh; bn = nn;
            }
            outX = bx; outY = by; outHits = bh; outN = bn; outRatio = br;
            if (Dbg != null) Dbg.Append("->(" + bx + "," + by + ")=" + (br * 100).ToString("F1") + "% "
                + (br >= FinePassRatio && bn >= FineMinProbes ? "OK " : "NO "));
            return br >= FinePassRatio && bn >= FineMinProbes;
        }

        // 评估一个候选：粗扫 → 中门 → ±1 邻域校正 + 细扫确认（细扫不过就记下最好成绩继续往下扫）
        private bool EvalCandidate(SearchCtx c, int dx, int dy,
                                   out int cx, out int cy, out int hits, out int n, out double ratio)
        {
            cx = cy = hits = n = 0; ratio = 0.0;
            if (!TestCoarse(c, dx, dy)) return false;
            if (!MidGate(c.BX + dx, c.BY + dy)) return false;
            long t0 = System.Diagnostics.Stopwatch.GetTimestamp();
            bool ok = Confirm(c, c.BX + dx, c.BY + dy, out cx, out cy, out hits, out n, out ratio);
            c.FineTicks += System.Diagnostics.Stopwatch.GetTimestamp() - t0;
            if (!ok && ratio > c.BestRatio) { c.BestRatio = ratio; c.BestHits = hits; c.BestN = n; c.BestDx = dx; c.BestDy = dy; }
            return ok;
        }

        private static void ResetSel(SearchCtx c)
        {
            c.HaveSel = false; c.SelX = c.SelY = c.SelDx = c.SelDy = 0;
            c.SelHits = c.SelN = 0; c.SelRatio = 0.0;
        }

        // 沿射线扫描用：候选通过就记下来，不立刻返回。
        // 命中率更高者胜；差在 0.4% 以内（周期纹理上必然出现多个几乎一样像的假位置）时：
        // 有步长先验（Expect>0）就选离上一步步长更近的，否则保持先出现的那个。
        private void Offer(SearchCtx c, int dx, int dy)
        {
            int cx, cy, h, n;
            double r;
            if (!EvalCandidate(c, dx, dy, out cx, out cy, out h, out n, out r)) return;
            bool take;
            if (!c.HaveSel) take = true;
            else if (r > c.SelRatio + 0.004) take = true;
            else if (r >= c.SelRatio - 0.004 && c.Expect > 0)
            {
                int off = Math.Abs(cx - c.BX) + Math.Abs(cy - c.BY);
                int old = Math.Abs(c.SelX - c.BX) + Math.Abs(c.SelY - c.BY);
                take = Math.Abs(off - c.Expect) < Math.Abs(old - c.Expect);
            }
            else take = false;
            if (take)
            {
                c.HaveSel = true;
                c.SelX = cx; c.SelY = cy; c.SelHits = h; c.SelN = n; c.SelRatio = r;
                c.SelDx = cx - c.BX; c.SelDy = cy - c.BY;
            }
        }

        private static bool CommitSel(SearchCtx c, out int ox, out int oy)
        {
            ox = 0; oy = 0;
            if (!c.HaveSel) return false;
            c.Cx = c.SelX; c.Cy = c.SelY; c.FHits = c.SelHits; c.FN = c.SelN; c.FRatio = c.SelRatio;
            ox = c.SelDx; oy = c.SelDy;
            return true;
        }

// 方向扫描：方向标志只做「优先扫描」——先只扫标志置 1 的方向（1 个方向=射线、相邻 2 个=象限、3 个=半平面），
// 都是按切比雪夫距离（max(|dx|,|dy|)）由近及远一圈一圈扫；这些方向都没扫到时，再用切比雪夫距离由近及远
// 扫整个平面兜底（不受方向标志限制）。(0,0)（原地没动）永远最先试。
        // 每条射线上的候选通过确认（严格：粗扫全中 → 中门 → 候选点直接细扫 ≥95%；水波：±1 邻域爬坡）后
        // 取命中率最高者，分差 0.4% 以内时用上一步步长挑（周期纹理平局）。
        private bool ScanRing(SearchCtx c, int r, bool up, bool down, bool left, bool right)
        {
            // 环 r 的四条边：上边 dy=-r、下边 dy=+r、左边 dx=-r、右边 dx=+r（角只算一次）
            if (up)
                for (int u = -r; u <= r; u++)
                {
                    if (u != 0 && !(u < 0 ? left : right)) continue;
                    Offer(c, u, -r);
                    if (c.Tested >= c.MaxTested) return false;
                }
            if (down)
                for (int u = -r; u <= r; u++)
                {
                    if (u != 0 && !(u < 0 ? left : right)) continue;
                    Offer(c, u, r);
                    if (c.Tested >= c.MaxTested) return false;
                }
            if (left)
                for (int u = -r + 1; u <= r - 1; u++)
                {
                    if (u != 0 && !(u < 0 ? up : down)) continue;
                    Offer(c, -r, u);
                    if (c.Tested >= c.MaxTested) return false;
                }
            if (right)
                for (int u = -r + 1; u <= r - 1; u++)
                {
                    if (u != 0 && !(u < 0 ? up : down)) continue;
                    Offer(c, r, u);
                    if (c.Tested >= c.MaxTested) return false;
                }
            return true;
        }

        private bool ScanDirections(SearchCtx c, out int ox, out int oy)
        {
            ox = 0; oy = 0;
            bool up = dirNeedUp, down = dirNeedDown, left = dirNeedLeft, right = dirNeedRight;
            int nDir = (up ? 1 : 0) + (down ? 1 : 0) + (left ? 1 : 0) + (right ? 1 : 0);
            string mode0 = nDir == 0 ? "原地" : ("方向" + PendingDirText());
            c.Mode = mode0;
            ResetSel(c);
            bool sameAsLast = nDir == 1 && ((left && lastAxis == 1 && lastSignX < 0) || (right && lastAxis == 1 && lastSignX > 0)
                                         || (up && lastAxis == 2 && lastSignY < 0) || (down && lastAxis == 2 && lastSignY > 0));
            c.Expect = sameAsLast ? lastStepAbs : 0;
            // 整个平面最多 (2R+1)² 个候选，上限跟着最大偏移走
            int cap = (2 * c.R + 1) * (2 * c.R + 1);
            if (c.MaxTested < cap) c.MaxTested = cap;
            Offer(c, 0, 0);
            // ① 优先：只扫方向标志置 1 的方向
            bool more = true;
            for (int r = 1; r <= c.R && nDir > 0 && more; r++) more = ScanRing(c, r, up, down, left, right);
            if (nDir > 0 && CommitSel(c, out ox, out oy)) return true;
            // ② 兜底：优先方向没扫到（或一个方向标志都没有）→ 切比雪夫全平面由近及远扫一遍
            if (nDir > 0) { c.Mode = mode0 + "→切比雪夫"; ResetSel(c); }
            else c.Mode = "原地→切比雪夫";
            c.MaxTested = c.Tested + cap;      // 兜底这一遍有自己的候选预算
            for (int r = 1; r <= c.R; r++) if (!ScanRing(c, r, true, true, true, true)) break;
            return CommitSel(c, out ox, out oy);
        }

        // 宽限扫描：严格 95% 一个都没过时的兜底。方向已经明确（键盘/手柄按着），但画面里有动态/撕裂像素
        // （横向走动时常见：真位移处细扫只有 85~94%）→ 沿方向射线逐点粗筛（放宽到容许 ~20% 探针不符），
        // 粗筛过的一律算完整细扫分；候选按自己的偏移取阈值（横向占用「横向拟合%」，其余用「纵向拟合%」），
        // 过阈值的里挑最高分，且要求它比 20px 以外的任何候选都高出 RelaxMargin 才采用。
        // （48px 周期砖纹会在 48px 外造出 83~88% 的假峰，用它和真峰的分差把关，假峰过不了。）
        private bool ScanRelaxed(SearchCtx c, out int ox, out int oy)
        {
            ox = 0; oy = 0;
            bool up = dirNeedUp, down = dirNeedDown, left = dirNeedLeft, right = dirNeedRight;
            int nDir = (up ? 1 : 0) + (down ? 1 : 0) + (left ? 1 : 0) + (right ? 1 : 0);
            if (nDir == 0) return false;
            int R = Math.Min(c.R, Math.Max(8, RelaxMaxStep));
            // 宽限扫描只在方向射线上（1~4 条射线 + 斜向 45°）逐点算「完整细扫分」。
            // 不再用粗扫（14 个点）做门控：画面有动态像素时，14 个点里撞上 3 个就会把真位移直接挡掉，
            // 而且会让后面的「次优峰」把关看不到真正的竞争者（假峰就更容易被放过）。
            // 射线总共 ≤ 500 个点，每点 500 次比较 ≈ 0.3ms，直接全算最稳。
            List<int> cdx = new List<int>(), cdy = new List<int>(), cdn = new List<int>();
            List<double> cr = new List<double>();
            for (int t = 0; t <= R; t++)
            {
                for (int d = 0; d < 9; d++)
                {
                    int dx, dy;
                    if (d == 0) { if (t != 0) continue; dx = 0; dy = 0; }
                    else if (d == 1) { if (!left) continue; dx = -t; dy = 0; }
                    else if (d == 2) { if (!right) continue; dx = t; dy = 0; }
                    else if (d == 3) { if (!up) continue; dx = 0; dy = -t; }
                    else if (d == 4) { if (!down) continue; dx = 0; dy = t; }
                    else if (d == 5) { if (!(left && up)) continue; dx = -t; dy = -t; }
                    else if (d == 6) { if (!(left && down)) continue; dx = -t; dy = t; }
                    else if (d == 7) { if (!(right && up)) continue; dx = t; dy = -t; }
                    else { if (!(right && down)) continue; dx = t; dy = t; }
                    if (t == 0 && d > 0) continue;
                    int h, n;
                    double r = FineRatio(c.BX + dx, c.BY + dy, out h, out n);
                    if (n < 8) continue;
                    cdx.Add(dx); cdy.Add(dy); cdn.Add(n); cr.Add(r);
                }
            }
            if (cdx.Count == 0) return false;
            // 过各自阈值的候选里挑最高分
            int bi = -1;
            for (int i = 0; i < cr.Count; i++)
            {
                if (cr[i] < RelaxRatioFor(cdx[i], cdy[i])) continue;
                if (bi < 0 || cr[i] > cr[bi]) bi = i;
            }
            if (bi < 0) return false;
            // 从最高分点做 ±1 邻域爬坡（Confirm 内部会爬到峰顶），取峰顶成绩
            int cx, cy, fh, fn;
            double fr;
            Confirm(c, c.BX + cdx[bi], c.BY + cdy[bi], out cx, out cy, out fh, out fn, out fr);
            int fdx = cx - c.BX, fdy = cy - c.BY;
            double thr = RelaxRatioFor(fdx, fdy);
            if (fr < thr || fn < FineMinProbes) return false;
            // 次优：离最终峰顶 ≥ 20px 的候选里最高的完整细扫分（挤在旁边的相邻点不算）
            double second = 0.0;
            for (int i = 0; i < cr.Count; i++)
            {
                int far = Math.Max(Math.Abs(cdx[i] - fdx), Math.Abs(cdy[i] - fdy));
                if (far >= 20 && cr[i] > second) second = cr[i];
            }
            if (fr < second + RelaxMargin) return false;
            c.Cx = cx; c.Cy = cy; c.FHits = fh; c.FN = fn; c.FRatio = fr;
            c.Mode = c.Mode + "宽限" + ((int)Math.Round(thr * 100)).ToString() + "%";
            ox = fdx; oy = fdy;
            return true;
        }

        // 核心：只抓探针 -> 粗扫 -> ±1 校正 -> 细扫 95% 确认 -> 这时才整屏抓一次导入画布
        private void Place(IFrameSource src, int fw, int fh, StitchStats st)
        {
            System.Diagnostics.Stopwatch swAll = System.Diagnostics.Stopwatch.StartNew();
            int bx = lastX, by = lastY, R = MaxOffset;

            EnsureProbes(fw, fh, R);
            int total = pFX.Length;
            if (pPix.Length != total * 3) pPix = new byte[total * 3];

            // 一次批量取色：粗扫 (N+4) + 细扫 (50N)
            System.Diagnostics.Stopwatch sg = System.Diagnostics.Stopwatch.StartNew();
            src.Sample(pFX, pFY, total, pPix);
            st.GrabMs = sg.ElapsedMilliseconds;

            SearchCtx c = new SearchCtx();
            c.FW = fw; c.FH = fh; c.BX = bx; c.BY = by; c.R = R;
            st.Probes = coarseCount;
            st.FineProbes = total - coarseCount;

            System.Diagnostics.Stopwatch swCoarse = System.Diagnostics.Stopwatch.StartNew();
            bool found = false;
            int ox, oy;
            // 只扫「待扫描标志 = 1」的方向（← → ↑ ↓ 四条射线；标志为 0 的方向不扫）。
            // (0,0) 原地没动永远最先试。键还按着时界面轮询每 15ms 会把该方向重新置 1；松手后标志
            // 停到下一次匹配成功才归 0，之后这个方向就不再扫了。
            c.AllowMiss = 0;
            found = ScanDirections(c, out ox, out oy);
            if (!found && HasRipple && c.Tested < c.MaxTested)
            {
                // 勾了「存在水波」才容许 1 个探针不符再扫一遍（水波会让个别探针像素漂移）
                c.AllowMiss = 1;
                found = ScanDirections(c, out ox, out oy);
            }
            if (!found && HasRipple)
            {
                // 宽限拟合：也只有勾了「存在水波」才用（静帧下不用近似，严格匹配不到就不落位，宁缺勿错）
                found = ScanRelaxed(c, out ox, out oy);
            }
            if (!HasRipple && c.Mode.IndexOf("方向") == 0) c.Mode += "严格";
            st.CoarseMs = swCoarse.ElapsedMilliseconds;
            if (Dbg != null) Dbg.Append("BASE(" + bx + "," + by + ") -> ");
            st.FineMs = TicksToMs(c.FineTicks);
            if (st.FineMs > st.CoarseMs) st.FineMs = st.CoarseMs;
            st.CoarseMs -= st.FineMs;
            st.Tested = c.Tested;
            st.ScanMode = c.Mode;

            if (!found)
            {
                st.Reason = "未匹配(粗扫" + c.Tested + " 探针" + coarseCount + "+" + (total - coarseCount) +
                    " 模式" + c.Mode + " 待扫" + PendingDirText() +
                    (c.BestN > 0 ? " 最好细扫" + c.BestHits + "/" + c.BestN + "=" + (c.BestRatio * 100).ToString("F0") + "%@(" + c.BestDx + "," + c.BestDy + ")" : "") + ")";
                st.FineTries = c.FineTries;
                st.FineHits = c.BestHits; st.FineTotal = c.BestN; st.FineRatio = c.BestRatio;

                st.EngineMs = swAll.ElapsedMilliseconds;
                return;
            }

            // 粗扫 + ±1 校正 + 细扫 95% 已在这一步里一起完成

            st.FineTries = c.FineTries;
            int px = c.Cx, py = c.Cy;
            double ratio = c.FRatio;
            st.FineHits = c.FHits; st.FineTotal = c.FN; st.FineRatio = ratio;

            // 确认通过：这一帧才真正抓屏，导入画布
            System.Diagnostics.Stopwatch swGrab = System.Diagnostics.Stopwatch.StartNew();
            int gw, gh;
            byte[] frame = src.GrabFull(out gw, out gh);
            st.FullGrabMs = swGrab.ElapsedMilliseconds;
            if (frame == null) { st.Reason = "抓屏失败"; st.EngineMs = swAll.ElapsedMilliseconds; return; }
            if (gw != fw || gh != fh)
            {
                st.Reason = "画面尺寸变化(" + gw + "x" + gh + ")";
                st.EngineMs = swAll.ElapsedMilliseconds;
                return;
            }

            System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
            // —— 稠密微调：只有勾了「存在水波」才做（静帧下细扫确认的就是精确落点，不需要再近似校准）。
            // 整帧已经抓到了手里，用整帧像素对画布上的重叠区做一次稠密比对，
            // 把落点在 ±RefineRadius 像素内校准到与画布内容逐像素对齐。
            // 原因：细扫只有 500 个探针，画面以沙地这种弱纹理为主时，命中率曲线在真位移附近很平
            //（±1px 只差 2~4%，探针噪声就有 ±1.5%），沿射线取最高分容易落到真位移旁边 1~3px；
            // 落下去以后再拿错位的画布当基准，误差就会一帧一帧累积（横向长距离走下来整片错位）。
            // 稠密比对（采样约 3000 点）±1px 的差别是稳定可见的，且以已写好的画布为基准不会漂。
            if (HasRipple)
            {
                int rdx, rdy;
                int rHits, rN;
                double rRatio;
                if (RefineDense(frame, fw, fh, px, py, out rdx, out rdy, out rHits, out rN, out rRatio))
                {
                    st.RefineDX = rdx - px; st.RefineDY = rdy - py; st.RefineRatio = rRatio;
                    px = rdx; py = rdy;
                }
            }
            // 画布不够大时会平移画布并改写 px，位移先记下来（方向先验要用真实帧间位移）
            int ndx = px - bx, ndy = py - by;
            // 这个方向匹配到了 → 对应「待扫描」标志置 0（之后不再扫这个方向；键若还按着，界面轮询会立刻再置回 1）
            if (ndx < 0) dirNeedLeft = false; else if (ndx > 0) dirNeedRight = false;
            if (ndy < 0) dirNeedUp = false; else if (ndy > 0) dirNeedDown = false;
            Ensure(px, py, fw, fh, ref px, ref py);
            int conf = Write(px, py, frame, valid, fw, fh);
            st.WriteMs = sw.ElapsedMilliseconds;
            st.Placed = true;
            st.DX = ndx; st.DY = ndy;
            st.PX = px; st.PY = py;
            st.Score = ratio; st.OverlapPx = st.FineTotal; st.ConflictPx = conf;
            st.Reason = "拼接成功(" + st.ScanMode + ")";
            // 更新主轴与方向先验：位移大的方向优先，且记住该方向的正负号与步长（一步没动就不动先验）
            if (ndx != 0 || ndy != 0)
            {
                if (Math.Abs(ndx) >= Math.Abs(ndy))
                {
                    lastAxis = 1;
                    if (ndx != 0) { lastSignX = ndx > 0 ? 1 : -1; lastStepAbs = Math.Abs(ndx); }
                }
                else
                {
                    lastAxis = 2;
                    if (ndy != 0) { lastSignY = ndy > 0 ? 1 : -1; lastStepAbs = Math.Abs(ndy); }
                }
            }
            st.Axis = (lastAxis == 1 ? "X" : "Y") + (lastAxis == 1 ? lastSignX : lastSignY);
            lastX = px; lastY = py;
            st.EngineMs = swAll.ElapsedMilliseconds;
        }

        // 稠密复核/微调：以画布已覆盖的像素为基准，在 (px,py) 的 ±RefineRadius 邻域里按采样格逐点打分，
        // 取命中率最高的整数偏移。分数相同（差 < 0.05%）时优先离原候选更近的。重叠样本太少时返回 false（保持原落点）。
        // 采样约 3000 点（步长随画面大小自适应）：对 1280x696 的帧约 3ms，而 ±1px 的差别在几千个点上是很稳的。
        private bool RefineDense(byte[] frame, int fw, int fh, int px, int py,
                                 out int ox, out int oy, out int oh, out int on, out double orat)
        {
            ox = px; oy = py; oh = 0; on = 0; orat = 0.0;
            int rad = Math.Max(0, RefineRadius);
            if (rad <= 0 || frame == null) return false;
            int step = Math.Max(2, (int)Math.Sqrt((double)fw * fh / 3000.0));
            // 先用中心偏移量出基准样本数（基准位置也可能有大量未覆盖像素：新开的地图边）
            int nBase = 0;
            for (int fy = 0; fy < fh; fy += step)
            {
                int cy = py + fy;
                if (cy < 0 || cy >= canvasH) continue;
                for (int fx = 0; fx < fw; fx += step)
                {
                    if (valid[fy * fw + fx] == 0) continue;
                    int cx = px + fx;
                    if (cx < 0 || cx >= canvasW) continue;
                    if (covered[cy * canvasW + cx] == 0) continue;
                    nBase++;
                }
            }
            if (nBase < 200) return false;
            int minN = Math.Max(120, nBase * 3 / 4);   // 有效样本明显变少的偏移（多半是新开地）不参与
            int bestX = px, bestY = py, bestHits = -1, bestN = 0, bestDist = int.MaxValue;
            double bestRatio = -1.0;
            for (int dy = -rad; dy <= rad; dy++)
                for (int dx = -rad; dx <= rad; dx++)
                {
                    int x0 = px + dx, y0 = py + dy;
                    int hits = 0, n = 0;
                    for (int fy = 0; fy < fh; fy += step)
                    {
                        int cy = y0 + fy;
                        if (cy < 0 || cy >= canvasH) continue;
                        int fi0 = fy * fw, ci0 = cy * canvasW;
                        for (int fx = 0; fx < fw; fx += step)
                        {
                            int fi = fi0 + fx;
                            if (valid[fi] == 0) continue;
                            int cx = x0 + fx;
                            if (cx < 0 || cx >= canvasW) continue;
                            int ci = ci0 + cx;
                            if (covered[ci] == 0) continue;
                            n++;
                            int bi = ci * 3, fj = fi * 3;
                            if (Math.Abs(canvas[bi] - frame[fj]) <= ColorTol
                                && Math.Abs(canvas[bi + 1] - frame[fj + 1]) <= ColorTol
                                && Math.Abs(canvas[bi + 2] - frame[fj + 2]) <= ColorTol) hits++;
                        }
                    }
                    if (n < minN) continue;
                    double r = (double)hits / n;
                    int dist = Math.Abs(dx) + Math.Abs(dy);
                    bool take = false;
                    if (bestRatio < 0) take = true;
                    else if (r > bestRatio + 0.0005) take = true;
                    else if (r >= bestRatio - 0.0005 && dist < bestDist) take = true;
                    if (take) { bestRatio = r; bestHits = hits; bestN = n; bestX = x0; bestY = y0; bestDist = dist; }
                }
            if (bestRatio < 0) return false;
            ox = bestX; oy = bestY; oh = bestHits; on = bestN; orat = bestRatio;
            return true;
        }

        private void Ensure(int px, int py, int fw, int fh, ref int outX, ref int outY)
        {
            int padL = Math.Max(0, -px), padT = Math.Max(0, -py);
            int padR = Math.Max(0, px + fw - canvasW), padB = Math.Max(0, py + fh - canvasH);
            outX = px + padL; outY = py + padT;
            if (padL == 0 && padT == 0 && padR == 0 && padB == 0) return;
            int nw = canvasW + padL + padR, nh = canvasH + padT + padB;
            byte[] nc = new byte[nw * nh * 3];
            byte[] ncover = new byte[nw * nh];
            ushort[] nconf = new ushort[nw * nh];
            for (int y = 0; y < canvasH; y++)
            {
                int dst = (y + padT) * nw + padL;
                Array.Copy(canvas, y * canvasW * 3, nc, dst * 3, canvasW * 3);
                Array.Copy(covered, y * canvasW, ncover, dst, canvasW);
                Array.Copy(conflict, y * canvasW, nconf, dst, canvasW);
            }
            canvas = nc; covered = ncover; conflict = nconf;
            canvasW = nw; canvasH = nh;
            originX -= padL; originY -= padT;
            if (bbX1 >= bbX0) { bbX0 += padL; bbX1 += padL; bbY0 += padT; bbY1 += padT; }
        }

        private int Write(int px, int py, byte[] frame, byte[] validArr, int fw, int fh)
        {
            Ensure(px, py, fw, fh, ref px, ref py);
            int clash = 0;
            int nx0 = int.MaxValue, nx1 = -1, ny0 = int.MaxValue, ny1 = -1;
            for (int fy = 0; fy < fh; fy++)
            {
                int cy = py + fy;
                bool rowHas = false;
                for (int fx = 0; fx < fw; fx++)
                {
                    int fi = fy * fw + fx;
                    if (validArr[fi] == 0) continue;
                    int cx = px + fx;
                    int ci = cy * canvasW + cx;
                    int bi = ci * 3, fj = fi * 3;
                    if (covered[ci] != 0)
                    {
                        int dr = Math.Abs(canvas[bi] - frame[fj]);
                        int dg = Math.Abs(canvas[bi + 1] - frame[fj + 1]);
                        int db = Math.Abs(canvas[bi + 2] - frame[fj + 2]);
                        if (dr > ColorTol || dg > ColorTol || db > ColorTol)
                        {
                            if (conflict[ci] < 65535) conflict[ci]++;
                            clash++;
                        }
                    }
                    else coveredCount++;
                    canvas[bi] = frame[fj];
                    canvas[bi + 1] = frame[fj + 1];
                    canvas[bi + 2] = frame[fj + 2];
                    covered[ci] = 1;
                    rowHas = true;
                    if (cx < nx0) nx0 = cx;
                    if (cx > nx1) nx1 = cx;
                }
                if (rowHas)
                {
                    if (cy < ny0) ny0 = cy;
                    if (cy > ny1) ny1 = cy;
                }
            }
            if (nx1 >= nx0)
            {
                if (nx0 < bbX0) bbX0 = nx0;
                if (nx1 > bbX1) bbX1 = nx1;
                if (ny0 < bbY0) bbY0 = ny0;
                if (ny1 > bbY1) bbY1 = ny1;
            }
            return clash;
        }

        public byte[] ExportRgb(out int w, out int h)
        {
            w = h = 0;
            if (canvas == null || bbX1 < bbX0 || bbY1 < bbY0) return null;
            int x0 = bbX0, y0 = bbY0, x1 = bbX1, y1 = bbY1;
            LastExportX = x0; LastExportY = y0;
            w = x1 - x0 + 1; h = y1 - y0 + 1;
            byte[] outRgb = new byte[w * h * 3];
            for (int y = 0; y < h; y++)
                Array.Copy(canvas, ((y0 + y) * canvasW + x0) * 3, outRgb, y * w * 3, w * 3);
            return outRgb;
        }
    }

    // =======================================================================
    //  置顶透明覆盖层：红框采集区 + 橙色20%遮罩框，浏览时鼠标穿透
    // =======================================================================
    internal class OverlayForm : Form
    {
        private static readonly Font MaskLabelFont = new Font("Microsoft YaHei UI", 8f);
        public IntPtr Target = IntPtr.Zero;
        public Rectangle ClientRect;              // 目标窗口客户区屏幕坐标
        public Rectangle Capture = new Rectangle(0, 0, 400, 300);   // 客户区局部坐标
        public List<MaskRect> Masks = new List<MaskRect>();

        public bool EditMode = false;
        public bool DrawingMask = false;
        // 用户手动隐藏覆盖层（「隐藏覆盖层」按钮）。采集期间若为 false，覆盖层保持可见，
        // 只在每次抓屏的瞬间 HideForGrab / 抓完 ShowAfterGrab，方便肉眼盯遮罩跟随
        public bool Suppressed = false;
        public event Action CaptureChanged;
        public event Action MasksChanged;
        public event Action<string> Hint;

        private Bitmap surf;                       // 分层窗口绘图面（ARGB）
        private Graphics gfx;
        private System.Windows.Forms.Timer follow;
        private int uid = 1;
        private bool dragging;
        private int dragKind;                      // 0=采集 1=遮罩 2=新遮罩
        private int dragIndex, dragHandle;
        private Point dragStart;
        private Rectangle dragOrig;
        private Rectangle pending;

        private const int HANDLE_R = 8;
        private const int H_TL = 0, H_T = 1, H_TR = 2, H_R = 3, H_BR = 4, H_B = 5, H_BL = 6, H_L = 7, H_IN = 8;

        public OverlayForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.Magenta;
            // 不用 TransparencyKey：与手动 UpdateLayeredWindow 冲突，且会使透明区鼠标行为不可控。
            // 透明/命中完全由 surf 的 alpha 通道与 WS_EX_TRANSPARENT 控制。

            int ex = Native.GetWindowLong(Handle, Native.GWL_EXSTYLE);
            ex |= Native.WS_EX_LAYERED | Native.WS_EX_TOOLWINDOW | Native.WS_EX_TRANSPARENT;
            Native.SetWindowLong(Handle, Native.GWL_EXSTYLE, ex);

            follow = new System.Windows.Forms.Timer();
            follow.Interval = 100;
            follow.Tick += delegate { Sync(); };
            follow.Start();
            this.MouseDown += Overlay_MouseDown;
            this.MouseMove += Overlay_MouseMove;
            this.MouseUp += Overlay_MouseUp;
        }

        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible) Redraw();
        }

        public void Attach(IntPtr hwnd)
        {
            Target = hwnd;
            Sync();
            if (!Visible && !Suppressed) Show();
        }

        // 显示/隐藏覆盖层（用户手动隐藏/显示，整段隐藏或整段显示）
        public void SetSuppressed(bool on)
        {
            Suppressed = on;
            if (on) { if (Visible) Hide(); }
            else if (Target != IntPtr.Zero) { Sync(); if (!Visible) Show(); }
        }

        // 采集线程每帧用：抓屏前藏、抓完立刻显示（直接 ShowWindow，不碰 WinForms 的 Visible，跨线程安全）。
        // 这两个调用会让覆盖层在采集时闪烁——这是有意的，方便肉眼观察人物遮罩与跟随算法。
        public void HideForGrab()
        {
            if (IsHandleCreated) Native.ShowWindow(Handle, Native.SW_HIDE);
        }

        public void ShowAfterGrab()
        {
            if (IsHandleCreated) Native.ShowWindow(Handle, Native.SW_SHOWNOACTIVATE);
        }

        public void Detach()
        {
            Target = IntPtr.Zero;
            Hide();
        }

        private void Sync()
        {
            if (Target == IntPtr.Zero) return;
            if (!Native.IsWindow(Target)) { Detach(); if (Hint != null) Hint("目标窗口已关闭"); return; }
            Rectangle r = Native.GetClientScreenRect(Target);
            if (r.Width <= 0 || r.Height <= 0) return;
            ClientRect = r;
            if (surf == null || surf.Width != r.Width || surf.Height != r.Height)
            {
                if (gfx != null) gfx.Dispose();
                if (surf != null) surf.Dispose();
                surf = new Bitmap(r.Width, r.Height, PixelFormat.Format32bppArgb);
                gfx = Graphics.FromImage(surf);
            }
            SetBounds(r.X, r.Y, r.Width, r.Height);
            Redraw();
        }

        public void SetPenetrate(bool on)
        {
            int ex = Native.GetWindowLong(Handle, Native.GWL_EXSTYLE);
            if (on) ex |= Native.WS_EX_TRANSPARENT;
            else ex &= ~Native.WS_EX_TRANSPARENT;
            Native.SetWindowLong(Handle, Native.GWL_EXSTYLE, ex);
            // 关键：扩展样式改动必须 SWP_FRAMECHANGED 才生效，否则覆盖层一直穿透、收不到鼠标
            Native.SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0,
                Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOZORDER |
                Native.SWP_NOACTIVATE | Native.SWP_FRAMECHANGED);
        }

        public void SetMode(bool edit)
        {
            EditMode = edit;
            if (!edit) { DrawingMask = false; dragging = false; pending = Rectangle.Empty; Cursor = Cursors.Default; }
            SetPenetrate(!edit);
            Redraw();
        }

        public void BeginDrawMask()
        {
            EditMode = true; DrawingMask = true; SetPenetrate(false);
            Cursor = Cursors.Cross;
            Redraw();   // 立即重绘为可命中状态（alpha=1），不能等定时器
            if (Hint != null) Hint("遮罩绘制：在窗口空白处按住左键拖出一个框");
        }

        public void SetCaptureFull()
        {
            Capture = new Rectangle(0, 0, Math.Max(1, ClientRect.Width), Math.Max(1, ClientRect.Height));
            Redraw();
            if (CaptureChanged != null) CaptureChanged();
        }

        public void RemoveMask(int uid)
        {
            for (int i = 0; i < Masks.Count; i++)
                if (Masks[i].Uid == uid) { Masks.RemoveAt(i); break; }
            if (Masks.Count == 0) this.uid = 1;   // 删光了，序号归 0，下一个重新从「遮罩1」开始
            Redraw();
            if (MasksChanged != null) MasksChanged();
        }

        public void ClearMasks()
        {
            Masks.Clear(); Redraw();
            if (MasksChanged != null) MasksChanged();
        }

        // 「清空所有」后遮罩序号归 0：下一个新遮罩重新叫「遮罩1」
        public void ResetUid() { uid = 1; }

        public int NewUid() { return uid++; }

        public void AddMask(MaskRect m)
        {
            Masks.Add(m);
            Redraw();
            if (MasksChanged != null) MasksChanged();
        }

        // ---------- 绘制 ----------
        public void Redraw()
        {
            if (gfx == null || surf == null) return;
            // 编辑/绘制模式整层填 alpha=1：视觉上仍全透明，但整层都能命中鼠标。
            // 分层窗口 alpha=0 的像素鼠标会穿透——这正是"空白处画遮罩收不到事件"的根因。
            gfx.Clear(EditMode ? Color.FromArgb(1, 0, 0, 0) : Color.Transparent);
            if (!Visible) return;

            // 采集区红框
            using (Pen pen = new Pen(Color.FromArgb(255, 48, 48), 2f))
            using (Brush fill = new SolidBrush(Color.FromArgb(18, 255, 48, 48)))
            {
                gfx.FillRectangle(fill, Capture);
                gfx.DrawRectangle(pen, Capture.X, Capture.Y, Capture.Width, Capture.Height);
            }

            // 遮罩：橙色 20% 透明实心框
            for (int i = 0; i < Masks.Count; i++)
            {
                MaskRect m = Masks[i];
                using (Brush fill = new SolidBrush(Color.FromArgb(51, 255, 165, 0)))
                using (Pen pen = new Pen(Color.FromArgb(255, 170, 20), 1f))
                {
                    gfx.FillRectangle(fill, m.X, m.Y, m.W, m.H);
                    gfx.DrawRectangle(pen, m.X, m.Y, m.W, m.H);
                }
                gfx.DrawString(m.Name, MaskLabelFont, Brushes.Orange, m.X + 2, m.Y + 1);
            }

            // 编辑模式控制点
            if (EditMode)
            {
                using (Brush hb = new SolidBrush(Color.FromArgb(230, 255, 255, 255)))
                using (Pen hp = new Pen(Color.Black, 1f))
                {
                    DrawHandles(gfx, Capture, hb, hp);
                    for (int i = 0; i < Masks.Count; i++)
                        if (!Masks[i].Locked)      // 程序自动摆放的跟随遮罩不给控制点，避免误拖
                            DrawHandles(gfx, new Rectangle(Masks[i].X, Masks[i].Y, Masks[i].W, Masks[i].H), hb, hp);
                }
            }

            if (DrawingMask && pending.Width > 2 && pending.Height > 2)
            {
                using (Brush fill = new SolidBrush(Color.FromArgb(70, 255, 180, 0)))
                using (Pen pen = new Pen(Color.Yellow, 2f))
                {
                    gfx.FillRectangle(fill, pending);
                    gfx.DrawRectangle(pen, pending);
                }
            }
            UpdateLayer();
        }

        private void DrawHandles(Graphics gr, Rectangle r, Brush b, Pen p)
        {
            Point[] hs = Handles(r);
            for (int i = 0; i < 8; i++) gr.FillRectangle(b, hs[i].X - 3, hs[i].Y - 3, 6, 6);
        }

        private void UpdateLayer()
        {
            if (!IsHandleCreated || surf == null) return;
            IntPtr screenDC = Native.GetDC(IntPtr.Zero);
            IntPtr memDC = Native.CreateCompatibleDC(screenDC);
            IntPtr hbmp = surf.GetHbitmap(Color.FromArgb(0));
            IntPtr old = Native.SelectObject(memDC, hbmp);
            Native.POINT ptDst = new Native.POINT(Left, Top);
            Native.SIZE sz = new Native.SIZE(surf.Width, surf.Height);
            Native.POINT ptSrc = new Native.POINT(0, 0);
            Native.BLENDFUNCTION blend = new Native.BLENDFUNCTION();
            blend.BlendOp = Native.AC_SRC_OVER;
            blend.BlendFlags = 0;
            SourceConstantAlphaSet(ref blend);
            blend.AlphaFormat = Native.AC_SRC_ALPHA;
            Native.UpdateLayeredWindow(Handle, screenDC, ref ptDst, ref sz, memDC, ref ptSrc,
                0, ref blend, Native.ULW_ALPHA);
            Native.SelectObject(memDC, old);
            Native.DeleteObject(hbmp);
            Native.DeleteDC(memDC);
            Native.ReleaseDC(IntPtr.Zero, screenDC);
        }

        private static void SourceConstantAlphaSet(ref Native.BLENDFUNCTION b) { b.SourceConstantAlpha = 255; }

        // ---------- 鼠标 ----------
        private int Hit(Rectangle box, Point p)
        {
            Point[] hs = Handles(box);
            for (int i = 0; i < 8; i++)
                if (Math.Abs(p.X - hs[i].X) <= HANDLE_R && Math.Abs(p.Y - hs[i].Y) <= HANDLE_R) return i;
            if (p.X >= box.X && p.X <= box.X + box.Width && p.Y >= box.Y && p.Y <= box.Y + box.Height) return H_IN;
            return -1;
        }

        private Point[] Handles(Rectangle b)
        {
            return new Point[] {
                new Point(b.X,b.Y), new Point(b.X+b.Width/2,b.Y), new Point(b.X+b.Width,b.Y),
                new Point(b.X+b.Width,b.Y+b.Height/2), new Point(b.X+b.Width,b.Y+b.Height),
                new Point(b.X+b.Width/2,b.Y+b.Height), new Point(b.X,b.Y+b.Height),
                new Point(b.X,b.Y+b.Height/2)
            };
        }

        // 命中优先级：遮罩控制点 > 采集区控制点 > 遮罩内部 > 采集区内部
        // 遮罩画在采集区上面，所以操作遮罩时不能被采集区抢走（采集区铺满整个客户区）
        private bool PickAt(Point p, out int kind, out int index, out int handle)
        {
            kind = -1; index = -1; handle = -1;
            int mi = -1, mh = -1;
            for (int i = Masks.Count - 1; i >= 0; i--)
            {
                MaskRect m = Masks[i];
                if (m.Locked) continue;
                int h = Hit(new Rectangle(m.X, m.Y, m.W, m.H), p);
                if (h >= 0) { mi = i; mh = h; break; }
            }
            int ch = Hit(Capture, p);
            if (mi >= 0 && mh != H_IN) { kind = 1; index = mi; handle = mh; return true; }
            if (ch >= 0 && ch != H_IN) { kind = 0; index = -1; handle = ch; return true; }
            if (mi >= 0) { kind = 1; index = mi; handle = H_IN; return true; }
            if (ch >= 0) { kind = 0; index = -1; handle = H_IN; return true; }
            return false;
        }

        private void Overlay_MouseDown(object sender, MouseEventArgs e)
        {
            if (!EditMode || e.Button != MouseButtons.Left) return;
            Point p = e.Location;
            if (DrawingMask)
            {
                pending = new Rectangle(p.X, p.Y, 0, 0);
                dragKind = 2; dragging = true; dragStart = p;
                return;
            }
            int kind, index, handle;
            if (!PickAt(p, out kind, out index, out handle)) return;
            dragKind = kind; dragIndex = index; dragHandle = handle; dragStart = p; dragging = true;
            dragOrig = kind == 0 ? Capture
                     : new Rectangle(Masks[index].X, Masks[index].Y, Masks[index].W, Masks[index].H);
        }

        private void Overlay_MouseMove(object sender, MouseEventArgs e)
        {
            if (!EditMode) return;
            Point p = e.Location;
            if (!dragging)
            {
                if (DrawingMask) Cursor = Cursors.Cross;
                else
                {
                    int k, idx, h;
                    if (!PickAt(p, out k, out idx, out h)) h = -1;
                    if (h == H_TL || h == H_BR) Cursor = Cursors.SizeNWSE;
                    else if (h == H_TR || h == H_BL) Cursor = Cursors.SizeNESW;
                    else if (h == H_T || h == H_B) Cursor = Cursors.SizeNS;
                    else if (h == H_L || h == H_R) Cursor = Cursors.SizeWE;
                    else if (h == H_IN) Cursor = Cursors.SizeAll;
                    else Cursor = Cursors.Default;
                }
                return;
            }

            if (dragKind == 2)
            {
                pending = new Rectangle(Math.Min(pending.X, p.X), Math.Min(pending.Y, p.Y),
                    Math.Abs(p.X - pending.X), Math.Abs(p.Y - pending.Y));
                Redraw(); return;
            }
            int dx = p.X - dragStart.X, dy = p.Y - dragStart.Y;
            int x = dragOrig.X, y = dragOrig.Y, w = dragOrig.Width, hh = dragOrig.Height;
            if (dragHandle == H_IN) { x += dx; y += dy; }
            else
            {
                int l = x, t = y, r = x + w, b = y + hh;
                if (dragHandle == H_TL || dragHandle == H_L || dragHandle == H_BL) l = Math.Min(x + dx, r - 4);
                if (dragHandle == H_TL || dragHandle == H_T || dragHandle == H_TR) t = Math.Min(y + dy, b - 4);
                if (dragHandle == H_TR || dragHandle == H_R || dragHandle == H_BR) r = Math.Max(x + w + dx, l + 4);
                if (dragHandle == H_BL || dragHandle == H_B || dragHandle == H_BR) b = Math.Max(y + hh + dy, t + 4);
                x = l; y = t; w = r - l; hh = b - t;
            }
            Rectangle box = Clamp(new Rectangle(x, y, w, hh));
            if (dragKind == 0) Capture = box;
            else { MaskRect m = Masks[dragIndex]; m.X = box.X; m.Y = box.Y; m.W = box.Width; m.H = box.Height; }
            Redraw();
        }

        private void Overlay_MouseUp(object sender, MouseEventArgs e)
        {
            if (!dragging) return;
            if (dragKind == 2)
            {
                DrawingMask = false; Cursor = Cursors.Default;
                Rectangle r = pending; pending = Rectangle.Empty;
                if (r.Width > 6 && r.Height > 6)
                {
                    MaskRect m = new MaskRect(r.X, r.Y, r.Width, r.Height, "遮罩" + uid, uid++);
                    Masks.Add(m);
                    if (Hint != null) Hint("已添加 " + m.ToString());
                    if (MasksChanged != null) MasksChanged();
                }
                Redraw();
            }
            else if (dragKind == 0 && CaptureChanged != null) CaptureChanged();
            else if (dragKind == 1 && MasksChanged != null) MasksChanged();
            dragging = false;
        }

        private Rectangle Clamp(Rectangle r)
        {
            int x = Math.Max(0, Math.Min(r.X, Math.Max(0, Width - 4)));
            int y = Math.Max(0, Math.Min(r.Y, Math.Max(0, Height - 4)));
            int w = Math.Max(4, Math.Min(r.Width, Width - x));
            int hh = Math.Max(4, Math.Min(r.Height, Height - y));
            return new Rectangle(x, y, w, hh);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (follow != null) follow.Dispose();
                if (gfx != null) gfx.Dispose();
                if (surf != null) surf.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    // =======================================================================
    //  画布显示：已拼地图 + 红框当前视野；自动缩放规则 + 滚轮手动缩放 / 左键拖拽平移
    // =======================================================================
    internal class CanvasPanel : Panel
    {
        private Bitmap image;
        private int imageOriginX, imageOriginY;
        public Rectangle ViewRect = Rectangle.Empty;
        public bool HasView = false;
        // 画布自动缩放（界面复选框）：
        //   true  = 始终缩放到整张画布可见，随画布增大自动缩小
        //   false = 镜头宽度恒为画布宽度的 1/2（缩放随画布变宽自动变化），视野靠 FollowView 跟随红框
        public bool AutoFit = true;
        // 用户手动滚轮缩放后置 true：此后"听用户指挥"，拼接期间不再用自动规则改缩放/平移，
        // 直到重新勾选/取消「画布自动缩放」或清空画布/开始新一轮采集才交还自动模式
        private bool manualZoom = false;
        private float scale = 1f;
        private float offX = 0, offY = 0;
        private bool panning;
        private Point lastPan;
        // 地图变大后出现滚动条（缩放/拖拽/FollowView 与滚动条双向同步）
        private HScrollBar hScroll;
        private VScrollBar vScroll;
        private int padX, padY;

        private int ViewWidth { get { return Math.Max(1, ClientSize.Width - (vScroll == null ? 0 : vScroll.Width)); } }
        private int ViewHeight { get { return Math.Max(1, ClientSize.Height - (hScroll == null ? 0 : hScroll.Height)); } }

        public CanvasPanel()
        {
            DoubleBuffered = true;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint |
                     ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.FromArgb(28, 30, 34);

            hScroll = new HScrollBar(); hScroll.Dock = DockStyle.Bottom;
            vScroll = new VScrollBar(); vScroll.Dock = DockStyle.Right;
            hScroll.Scroll += Canvas_Scroll; vScroll.Scroll += Canvas_Scroll;
            Controls.Add(hScroll); Controls.Add(vScroll);

            this.MouseWheel += Canvas_MouseWheel;
            this.MouseDown += Canvas_MouseDown;
            this.MouseMove += Canvas_MouseMove;
            this.MouseUp += Canvas_MouseUp;
        }

        // 切换到自动/非自动前清掉手动缩放状态（界面复选框切换时调用）
        public void SetAutoFit(bool on)
        {
            AutoFit = on;
            manualZoom = false;
            ApplyZoom();
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            ApplyZoom();          // 面板尺寸变了，缩放规则要重算
        }

        private void Canvas_Scroll(object sender, ScrollEventArgs e)
        {
            offX = padX - hScroll.Value;
            offY = padY - vScroll.Value;
            Invalidate();
        }

        // 根据当前图像尺寸/缩放刷新滚动条；同时用滚动条值校正 offX/offY
        private void UpdateScrollRange()
        {
            if (hScroll == null || vScroll == null) return;
            if (image == null) { hScroll.Enabled = false; vScroll.Enabled = false; return; }
            int iw = Math.Max(1, (int)Math.Ceiling(image.Width * scale));
            int ih = Math.Max(1, (int)Math.Ceiling(image.Height * scale));
            int contentW = iw + 32, contentH = ih + 32;
            bool needX = contentW > ViewWidth, needY = contentH > ViewHeight;
            hScroll.Enabled = needX; vScroll.Enabled = needY;
            hScroll.LargeChange = Math.Max(1, ViewWidth);
            vScroll.LargeChange = Math.Max(1, ViewHeight);
            // WinForms ScrollBar 的有效上限是 Maximum-LargeChange+1，这里补偿
            hScroll.Maximum = needX ? contentW - ViewWidth + hScroll.LargeChange : 0;
            vScroll.Maximum = needY ? contentH - ViewHeight + vScroll.LargeChange : 0;
            padX = needX ? 0 : (ViewWidth - iw) / 2;
            padY = needY ? 0 : (ViewHeight - ih) / 2;
            int vx = (int)Math.Round(padX - offX), vy = (int)Math.Round(padY - offY);
            if (vx < 0) vx = 0; if (vx > hScroll.Maximum) vx = hScroll.Maximum;
            if (vy < 0) vy = 0; if (vy > vScroll.Maximum) vy = vScroll.Maximum;
            if (hScroll.Value != vx) hScroll.Value = vx;
            if (vScroll.Value != vy) vScroll.Value = vy;
            offX = padX - hScroll.Value;
            offY = padY - vScroll.Value;
        }

        public void SetImage(Bitmap bmp, int ox, int oy)
        {
            imageOriginX = ox; imageOriginY = oy;
            if (image != null && !object.ReferenceEquals(image, bmp)) image.Dispose();
            image = bmp;
            ApplyZoom();          // 画布变大/缩小后按当前规则重算缩放
        }

        // 按缩放规则重算 scale（画布变化、面板缩放、切换复选框时调用）
        public void ApplyZoom()
        {
            if (image == null || image.Width <= 0 || image.Height <= 0) { UpdateScrollRange(); Invalidate(); return; }
            // 手动滚轮过：缩放/平移完全听用户的，自动规则让位
            if (manualZoom) { UpdateScrollRange(); Invalidate(); return; }
            if (AutoFit)
            {
                // 整张画布可见：留边距（要大于 UpdateScrollRange 里的 32px 内容留白，避免冒出滚动条）
                float s = Math.Min((float)(ViewWidth - 40) / image.Width, (float)(ViewHeight - 40) / image.Height);
                if (s > 1f) s = 1f;
                if (s < 0.02f) s = 0.02f;
                scale = s;
                offX = 0; offY = 0;      // 画布小于视口时由 UpdateScrollRange 居中
            }
            else
            {
                // 镜头宽度恒为画布宽度的 1/2
                float s = 2f * ViewWidth / image.Width;
                if (s < 0.02f) s = 0.02f;
                if (s > 8f) s = 8f;
                scale = s;
            }
            UpdateScrollRange();
            Invalidate();
        }

        // 让当前视野红框保持在可视区中央附近：地图长大或镜头移动时自动平移视图
        public void FollowView()
        {
            if (image == null || !HasView) return;
            if (AutoFit) return;      // 整张画布都看得见，不需要跟随平移
            if (manualZoom) return;   // 用户手动缩放/平移过，不再自动拉视野
            // 视野框在"显示图"坐标系里的位置与尺寸
            float vx = (ViewRect.X - imageOriginX) * scale + offX;
            float vy = (ViewRect.Y - imageOriginY) * scale + offY;
            float vw = ViewRect.Width * scale, vh = ViewRect.Height * scale;
            float cx = vx + vw / 2, cy = vy + vh / 2;

            // 中心落在可视区中间 50% 之外时，平移视图把它拉回中心（留死区避免抖动）
            float dx = 0, dy = 0;
            float left = ViewWidth * 0.25f, right = ViewWidth * 0.75f;
            float top = ViewHeight * 0.25f, bottom = ViewHeight * 0.75f;
            if (cx < left) dx = left - cx;
            else if (cx > right) dx = right - cx;
            if (cy < top) dy = top - cy;
            else if (cy > bottom) dy = bottom - cy;
            if (Math.Abs(dx) < 0.5f && Math.Abs(dy) < 0.5f) return;
            offX += dx; offY += dy;
            UpdateScrollRange();
            Invalidate();
        }

        public void ClearCanvas()
        {
            if (image != null) { image.Dispose(); image = null; }
            HasView = false;
            manualZoom = false;       // 新一轮采集/清空画布：交还自动缩放
            UpdateScrollRange();
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);
            g.ResetTransform();
            g.SetClip(new Rectangle(0, 0, ViewWidth, ViewHeight));   // 不画到滚动条下面
            if (image == null)
            {
                string s = "画布为空 —— 点【开始】后边走边拼，地图会逐步长出来";
                using (Brush b = new SolidBrush(Color.FromArgb(140, 145, 155)))
                    g.DrawString(s, Font, b, new PointF(16, Height / 2 - 10));
                return;
            }
            g.TranslateTransform(offX, offY);
            g.ScaleTransform(scale, scale);
            g.DrawImage(image, 0, 0);

            if (HasView)
            {
                using (Pen vp = new Pen(Color.FromArgb(255, 48, 48), 2f / scale))
                using (Brush vb = new SolidBrush(Color.FromArgb(14, 255, 48, 48)))
                {
                    int x = ViewRect.X - imageOriginX, y = ViewRect.Y - imageOriginY;
                    g.FillRectangle(vb, x, y, ViewRect.Width, ViewRect.Height);
                    g.DrawRectangle(vp, x, y, ViewRect.Width, ViewRect.Height);
                }
            }
            g.ResetTransform();
            g.DrawString(image.Width + "x" + image.Height + "  " + (int)(scale * 100) + "%",
                Font, Brushes.Silver, 8, 6);
            g.ResetClip();
        }

        // 滚轮手动缩放：一旦用户滚过滚轮，缩放和平移就"听用户指挥"（manualZoom=true），
        // 拼接过程中的自动缩放/自动跟随都不再改动视图；直到重新切换「画布自动缩放」或清空画布/重新开始。
        private void Canvas_MouseWheel(object sender, MouseEventArgs e)
        {
            if (image == null) return;
            manualZoom = true;
            float old = scale;
            float f = e.Delta > 0 ? 1.15f : 1f / 1.15f;
            float nw = Math.Max(0.05f, Math.Min(8f, old * f));
            float wx = (e.X - offX) / old, wy = (e.Y - offY) / old;
            offX = e.X - wx * nw; offY = e.Y - wy * nw;
            scale = nw;
            UpdateScrollRange();
            Invalidate();
        }

        private void Canvas_MouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left && (!AutoFit || manualZoom)) { panning = true; lastPan = e.Location; }
        }
        private void Canvas_MouseMove(object sender, MouseEventArgs e)
        {
            if (panning)
            {
                offX += e.X - lastPan.X; offY += e.Y - lastPan.Y;
                lastPan = e.Location;
                UpdateScrollRange();
                Invalidate();
            }
        }
        private void Canvas_MouseUp(object sender, MouseEventArgs e) { panning = false; }
    }

    // =======================================================================
    //  主窗口
    // =======================================================================
    internal class MainForm : Form
    {
        private ComboBox cboWin;
        private NumericUpDown numSample;
        private Button btnStart, btnStop, btnSave, btnClearCanvas, btnAddMask, btnClearAll, btnEdit, btnPerson77, btnRefresh, btnOverlay;
        private ListBox lstMasks;
        private CheckBox chkAutoFit, chkRipple;
        private TextBox txtLog;
        private Label lblStat;
        private CanvasPanel canvas;
        private OverlayForm overlay;
        // 用户是否手动隐藏了覆盖层（采集期间默认保持显示、只在抓屏瞬间隐藏再立刻显示 → 闪烁；用户点「隐藏覆盖层」才整段不显示）
        private volatile bool overlayHidden = false;

        // 人物跟随遮罩（1 本体 + 3 跟随）：本体宽高取「角色宽度 / 角色高度」，位置落在采集区正中
        private const int PersonFollowCount = 4;
        private bool followPerson = false;
        private List<int> personUids = new List<int>();
        // 人物动向：主方向（0=未知 1=上 2=下 3=左 4=右）+ 最近一次 X / Y 轴的变化方向（+1 正方向，-1 负方向）
        private int followDir = 0;
        private int lastXSign = 0, lastYSign = 0;
        private double dirAccX, dirAccY;      // 主方向判定用的累计位移
        private double axisAccX, axisAccY;    // 记录“上一次 X/Y 轴变化”用的累计位移
        private string lastMaskSig = "";

        // ---------- 方向输入（键盘 / 手柄）：只读，不装钩子、不注入 ----------
        // 键盘用 GetAsyncKeyState 轮询（游戏窗口有焦点时也能读到，不拦截、不改变按键行为）
        // 手柄用 XInput 轮询（15ms 一次，同样只读）
        private PadBox padBox;
        private CheckBox chkUseInput;
        private Label lblInput;
        private System.Windows.Forms.Timer padTimer;
        private int[] dirVk = new int[4];        // 自定义绑定的虚拟键码（0=没绑）
        private ushort[] dirPad = new ushort[4]; // 自定义绑定的手柄按钮位（0=没绑）
        private int capDir = -1;                 // 正在等用户按键的方向
        private int dirX, dirY;                  // 当前输入方向（-1/0/1）
        // 给拼接引擎的方向提示：正在按的方向 + 刚松手后 450ms 的记忆（避免采样正好落在松手之后）
        private int hintX, hintY;
        private int lastInputX = 0, lastInputY = 0, lastInputTick = 0;
        private const int InputMemoryMs = 450;
        private int padHot = -1;                 // 十字界面上高亮的方向
        private static readonly string[] DirName = { "上", "下", "左", "右" };

        private Stitcher stitcher = new Stitcher();
        private List<WindowInfo> windows = new List<WindowInfo>();
        private IntPtr curHwnd = IntPtr.Zero;
        private Thread worker;
        private volatile bool running;
        private object lockObj = new object();
        private System.Windows.Forms.Timer checkTimer;

        private static readonly Font UIFont = new Font("Microsoft YaHei UI", 9f);

        public MainForm()
        {
            Text = "MapStitcher V" + Stitcher.AppVersion + " —— 游戏画面地图拼接工具";
            Size = new Size(1200, 1180);
            MinimumSize = new Size(1000, 700);
            StartPosition = FormStartPosition.CenterScreen;
            Font = UIFont;
            BackColor = Color.FromArgb(30, 32, 36);
            ForeColor = Color.FromArgb(216, 220, 227);

            BuildUi();

            KeyPreview = true;          // 绑定时能收到按键（不装钩子，只在本窗口有焦点时）
            StartInput();               // 方向输入轮询（键盘 GetAsyncKeyState + 手柄 XInput）

            overlay = new OverlayForm();
            overlay.CaptureChanged += delegate { Log("采集区：X=" + overlay.Capture.X + " Y=" + overlay.Capture.Y + " W=" + overlay.Capture.Width + " H=" + overlay.Capture.Height); };
            overlay.MasksChanged += delegate { OnMasksChanged(); };
            overlay.Hint += delegate(string s) { Log(s); };

            RefreshWindows();
            checkTimer = new System.Windows.Forms.Timer();
            checkTimer.Interval = 600;
            checkTimer.Tick += delegate { CheckTarget(); };
            checkTimer.Start();

            Log("MapStitcher V" + Stitcher.AppVersion + " 就绪。选窗口 → 红框定采集区 → 画橙色遮罩 → 开始。");
            Log("本次日志文件：" + logPath);
        }

        // ---------- UI ----------
        private void BuildUi()
        {
            // ---------- 顶部工具栏（横向）----------
            Panel top = new Panel();
            top.Dock = DockStyle.Top;
            top.Height = 46;

            Label l1 = new Label(); l1.Text = "窗口"; l1.Location = new Point(10, 14); l1.AutoSize = true; top.Controls.Add(l1);
            cboWin = new ComboBox(); cboWin.DropDownStyle = ComboBoxStyle.DropDownList;
            cboWin.Location = new Point(46, 10); cboWin.Width = 380; top.Controls.Add(cboWin);
            btnRefresh = Btn("刷新", 432, 10, 52, 26); btnRefresh.Click += delegate { RefreshWindows(); }; top.Controls.Add(btnRefresh);

            Label l2 = new Label(); l2.Text = "采样帧率"; l2.Location = new Point(492, 14); l2.AutoSize = true; top.Controls.Add(l2);
            numSample = new NumericUpDown(); numSample.Minimum = 1; numSample.Maximum = 240;
            numSample.Value = 9; numSample.Location = new Point(556, 10); numSample.Width = 60; top.Controls.Add(numSample);
            Label l2b = new Label(); l2b.Text = "帧"; l2b.Location = new Point(620, 14); l2b.AutoSize = true; top.Controls.Add(l2b);

            btnStart = Btn("▶ 开始", 650, 10, 80, 26); btnStart.BackColor = Color.FromArgb(30, 111, 219);
            btnStart.ForeColor = Color.White; btnStart.Click += delegate { OnStart(); }; top.Controls.Add(btnStart);
            btnStop = Btn("■ 停止", 736, 10, 72, 26); btnStop.Enabled = false; btnStop.Click += delegate { OnStop(); }; top.Controls.Add(btnStop);
            btnSave = Btn("保存 PNG", 814, 10, 88, 26); btnSave.Click += delegate { OnSave(); }; top.Controls.Add(btnSave);
            btnClearCanvas = Btn("清空画布", 908, 10, 88, 26); btnClearCanvas.Click += delegate { OnClearCanvas(); }; top.Controls.Add(btnClearCanvas);
            Controls.Add(top);

            // ---------- 左侧（窄，全部纵向）----------
            Panel left = new Panel();
            left.Dock = DockStyle.Left;
            left.Width = 236;

            // 遮罩区域：全部纵向
            GroupBox gm = new GroupBox(); gm.Text = "遮罩区域";
            gm.SetBounds(6, 6, 224, 298); gm.ForeColor = Color.FromArgb(138, 180, 248);
            // 字体减小一号（9pt → 8pt），避免遮罩说明和列表文字显示不全
            Font small = new Font("Microsoft YaHei UI", 8f);
            gm.Font = small;
            Label tip = new Label(); tip.Text = "遮罩区不参与匹配、不写入地图 → 留空洞";
            tip.Location = new Point(10, 20); tip.Size = new Size(206, 28); tip.ForeColor = Color.FromArgb(232, 163, 61);
            tip.Font = small; gm.Controls.Add(tip);
            lstMasks = new ListBox(); lstMasks.SetBounds(10, 50, 204, 78);
            lstMasks.BackColor = Color.FromArgb(25, 28, 32); lstMasks.ForeColor = Color.Silver;
            lstMasks.Font = small; gm.Controls.Add(lstMasks);
            btnPerson77 = Btn("人物跟随遮罩（1+3）", 10, 134, 204, 26);
            btnPerson77.Click += delegate { AddPersonMask(); }; gm.Controls.Add(btnPerson77);
            btnAddMask = Btn("＋ 画遮罩", 10, 166, 204, 26); btnAddMask.Click += delegate { OnAddMask(); }; gm.Controls.Add(btnAddMask);
            btnClearAll = Btn("清空所有", 10, 198, 204, 26); btnClearAll.Click += delegate { OnClearAllMasks(); }; gm.Controls.Add(btnClearAll);
            btnEdit = Btn("退出编辑", 10, 230, 204, 26); btnEdit.Click += delegate { OnExitEdit(); }; gm.Controls.Add(btnEdit);
            // 采集区/遮罩区在游戏画面上的红框、橙框：可整体显示/隐藏
            btnOverlay = Btn("隐藏覆盖层", 10, 262, 204, 26);
            btnOverlay.Click += delegate { ToggleOverlay(); };
            gm.Controls.Add(btnOverlay);
            left.Controls.Add(gm);

            // 参数区域：全部纵向
            GroupBox gp = new GroupBox(); gp.Text = "参数（一般无需改动）";
            gp.SetBounds(6, 312, 224, 318); gp.ForeColor = Color.FromArgb(138, 180, 248);
            gp.Controls.Add(Lbl("角色宽度", 12, 26));
            NumericUpDown tw = Num(84, 22, 66, 200, 4, 512); gp.Controls.Add(tw);
            gp.Controls.Add(Lbl("角色高度", 12, 56));
            NumericUpDown th = Num(84, 52, 66, 200, 4, 512); gp.Controls.Add(th);
            gp.Controls.Add(Lbl("色彩容差", 12, 86));
            NumericUpDown tol = Num(84, 82, 66, 30, 0, 255); gp.Controls.Add(tol);
            gp.Controls.Add(Lbl("最大偏移", 12, 116));
            NumericUpDown mo = Num(84, 112, 66, 240, 1, 480); gp.Controls.Add(mo);
            gp.Controls.Add(Lbl("探针数量", 12, 146));
            NumericUpDown pr = Num(84, 142, 66, 10, 1, 200); gp.Controls.Add(pr);
            gp.Controls.Add(Lbl("细扫倍数", 12, 176));
            NumericUpDown fm = Num(84, 172, 66, 50, 1, 500); gp.Controls.Add(fm);
            // 宽限拟合阈值（%）：严格 95% 没过时，横向/纵向各自放宽到这个分数才落位
            gp.Controls.Add(Lbl("横向拟合%", 8, 206));
            NumericUpDown fx = Num(84, 202, 66, 90, 50, 100); gp.Controls.Add(fx);
            gp.Controls.Add(Lbl("纵向拟合%", 8, 236));
            NumericUpDown fy = Num(84, 232, 66, 90, 50, 100); gp.Controls.Add(fy);
            chkAutoFit = new CheckBox(); chkAutoFit.Text = "画布自动缩放"; chkAutoFit.Checked = true;
            chkAutoFit.Location = new Point(12, 260); chkAutoFit.AutoSize = true;
            chkAutoFit.CheckedChanged += delegate { ApplyCanvasMode(); };
            gp.Controls.Add(chkAutoFit);
            // 「存在水波」：勾上才启用 ±1 邻域校正 / 宽限拟合 / 稠密微调（水波晃动会让画面局部像素漂 ±1px）；
            // 不勾 = 静帧严格模式：粗扫探针必须全部一致 → 直接在候选点细扫，≥95% 才落位。
            chkRipple = new CheckBox(); chkRipple.Text = "存在水波（±1邻域/宽限拟合）"; chkRipple.Checked = false;
            chkRipple.Location = new Point(12, 286); chkRipple.AutoSize = true;
            chkRipple.CheckedChanged += delegate
            {
                ApplyParams();
                Log(chkRipple.Checked
                    ? "存在水波：已勾选 → 启用 ±1 邻域校正 / 宽限拟合 / 稠密微调（近似拟合）"
                    : "存在水波：未勾选 → 严格模式（粗扫探针全部一致 → 直接细扫 95%，无 ±1 邻域、无宽限拟合、无稠密微调）");
            };
            gp.Controls.Add(chkRipple);
            numRoleW = tw; numRoleH = th; numTol = tol; numMaxOff = mo; numProbe = pr; numFineMult = fm;
            numFitX = fx; numFitY = fy;
            left.Controls.Add(gp);

            // 方向输入（键盘 / 手柄）：十字界面，点某一瓣 → 按一下键盘或手柄键完成绑定；右键清掉绑定
            GroupBox gi = new GroupBox(); gi.Text = "方向输入（键盘 / 手柄）";
            gi.SetBounds(6, 634, 224, 190); gi.ForeColor = Color.FromArgb(138, 180, 248);
            gi.Font = small;
            padBox = new PadBox();
            padBox.SetBounds(10, 20, 204, 104);
            padBox.BackColor = Color.FromArgb(26, 29, 34);
            padBox.MouseDown += delegate(object s, MouseEventArgs e) { OnPadMouseDown(e); };
            padBox.Paint += delegate(object s, PaintEventArgs e) { DrawPad(e.Graphics); };
            gi.Controls.Add(padBox);
            chkUseInput = new CheckBox(); chkUseInput.Text = "方向输入控制跟随遮罩"; chkUseInput.Checked = true;
            chkUseInput.Location = new Point(10, 128); chkUseInput.AutoSize = true; chkUseInput.Font = small;
            chkUseInput.CheckedChanged += delegate
            {
                Log(chkUseInput.Checked ? "跟随遮罩改为按方向输入排布（按 WASD / 方向键 / 手柄，十字界面会亮）"
                                        : "跟随遮罩改回按画面位移判断方向");
                ApplyInputDirection();
            };
            gi.Controls.Add(chkUseInput);
            lblInput = new Label(); lblInput.SetBounds(10, 150, 204, 34);
            lblInput.Font = small; lblInput.ForeColor = Color.FromArgb(150, 158, 170);
            lblInput.Text = "默认 WASD / 方向键 / 手柄十字键 + 左摇杆。点某一瓣可改绑，右键清除。";
            gi.Controls.Add(lblInput);
            left.Controls.Add(gi);

            lblStat = new Label(); lblStat.SetBounds(10, 832, 216, 110);
            lblStat.ForeColor = Color.FromArgb(159, 208, 255); lblStat.AutoSize = false; left.Controls.Add(lblStat);
            Controls.Add(left);

            // 画布
            canvas = new CanvasPanel();
            canvas.Dock = DockStyle.Fill;
            Controls.Add(canvas);

            // 日志
            Panel bot = new Panel(); bot.Dock = DockStyle.Bottom; bot.Height = 130;
            txtLog = new TextBox(); txtLog.Multiline = true; txtLog.ReadOnly = true; txtLog.ScrollBars = ScrollBars.Vertical;
            txtLog.Dock = DockStyle.Fill; txtLog.BackColor = Color.FromArgb(25, 28, 32);
            txtLog.ForeColor = Color.FromArgb(190, 195, 203); bot.Controls.Add(txtLog);
            Controls.Add(bot);

            // WinForms 逆序停靠：集合索引大的先停边缘。目标 bot→top→left→canvas。
            Controls.SetChildIndex(canvas, 0);
            Controls.SetChildIndex(left, 1);
            Controls.SetChildIndex(top, 2);
            Controls.SetChildIndex(bot, 3);
        }

        private NumericUpDown numRoleW, numRoleH, numTol, numMaxOff, numProbe, numFineMult, numFitX, numFitY;

        private static Button Btn(string text, int x, int y, int w, int h)
        {
            Button b = new Button(); b.Text = text; b.SetBounds(x, y, w, h);
            b.BackColor = Color.FromArgb(45, 50, 58); b.ForeColor = Color.FromArgb(216, 220, 227);
            b.FlatStyle = FlatStyle.Flat; b.FlatAppearance.BorderColor = Color.FromArgb(69, 75, 85);
            return b;
        }
        private static Label Lbl(string text, int x, int y)
        {
            Label l = new Label(); l.Text = text; l.SetBounds(x, y, 72, 22);
            l.ForeColor = Color.FromArgb(200, 205, 213); return l;
        }
        private static NumericUpDown Num(int x, int y, int w, int val, int min, int max)
        {
            NumericUpDown n = new NumericUpDown(); n.SetBounds(x, y, w, 22);
            n.Minimum = min; n.Maximum = max; n.Value = val;
            n.BackColor = Color.FromArgb(42, 47, 54); n.ForeColor = Color.FromArgb(216, 220, 227);
            return n;
        }

        // ---------- 逻辑 ----------
        private void RefreshWindows()
        {
            windows = WindowUtil.ListWindows();
            cboWin.Items.Clear();
            for (int i = 0; i < windows.Count; i++) cboWin.Items.Add(windows[i]);
            if (windows.Count > 0) cboWin.SelectedIndex = 0;
            Log("窗口列表已刷新（" + windows.Count + " 个）");
        }

        private void CheckTarget()
        {
            if (cboWin.SelectedIndex < 0 || cboWin.SelectedIndex >= windows.Count) return;
            IntPtr h = windows[cboWin.SelectedIndex].Handle;
            if (h == curHwnd) return;
            if (!Native.IsWindow(h)) { RefreshWindows(); return; }
            curHwnd = h;
            overlay.Attach(h);
            overlay.SetCaptureFull();
            Log("已绑定窗口 " + h + "，采集区=客户区 " + overlay.ClientRect.Width + "×" + overlay.ClientRect.Height +
                "（无边框/自绘标题栏的窗口已自动扣除顶部标题栏高度）");
        }

        private void RefreshMaskList()
        {
            lstMasks.Items.Clear();
            for (int i = 0; i < overlay.Masks.Count; i++) lstMasks.Items.Add(overlay.Masks[i]);
        }

        private void OnMasksChanged()
        {
            RefreshMaskList();
            // 用户拖动/缩放了「人物本体」：跟随遮罩立刻同步宽高并重新贴合排列
            if (followPerson) ApplyPersonFollow();
        }

        private void OnAddMask()
        {
            if (curHwnd == IntPtr.Zero) { MessageBox.Show("请先选择窗口"); return; }
            overlay.Attach(curHwnd);
            overlay.BeginDrawMask();
            btnEdit.Text = "退出编辑";
        }

        // 「清空所有」：一次清掉全部遮罩（含人物跟随组）
        private void OnClearAllMasks()
        {
            int n = overlay.Masks.Count;
            if (n == 0) return;
            if (followPerson) StopPersonFollow("人物跟随已停止（遮罩已清空）");
            overlay.ClearMasks();
            overlay.ResetUid();          // 清空后遮罩序号归 0（下一个加的遮罩重新从「遮罩1」开始）
            FeedMasks();
            Log("已清空所有遮罩（" + n + "个）");
        }

        private void OnExitEdit()
        {
            overlay.SetMode(false);
            overlay.DrawingMask = false;
            Log("已退出编辑/绘制模式，鼠标穿透到游戏");
        }

        private void OnClearCanvas()
        {
            if (running) { MessageBox.Show("请先停止采集再清空画布"); return; }
            lock (lockObj) stitcher.Reset();
            canvas.ClearCanvas();
            lblStat.Text = "";
            Log("画布已清空");
        }

        // 人物跟随遮罩：只盖住第 1 个人物本体，宽高取界面上的「角色宽度 / 角色高度」，位置落在采集区正中。
        // 3 个跟随遮罩没有自己的宽高（永远取本体宽高），按“人物往哪走”拼成 2×2 方块：
        //   遮罩1 永远在本体正后方；遮罩2 在遮罩1 的侧后方（哪一侧由上一次垂直轴的变化决定）；遮罩3 补角成方块。
        private void AddPersonMask()
        {
            if (curHwnd == IntPtr.Zero) { MessageBox.Show("请先选择窗口"); return; }
            if (followPerson) { StopPersonFollow("已关闭人物跟随（现有遮罩保留，可继续手动调整）"); return; }

            Rectangle cap = overlay.Capture;
            if (cap.Width < 8 || cap.Height < 8) cap = new Rectangle(0, 0, overlay.ClientRect.Width, overlay.ClientRect.Height);
            int w = Math.Max(4, Math.Min((int)numRoleW.Value, cap.Width));
            int h = Math.Max(4, Math.Min((int)numRoleH.Value, cap.Height));
            int x = cap.X + (cap.Width - w) / 2;      // 采集区正中
            int y = cap.Y + (cap.Height - h) / 2;

            personUids.Clear();
            followDir = 0; lastXSign = 0; lastYSign = 0;
            dirAccX = dirAccY = axisAccX = axisAccY = 0;
            for (int i = 0; i < PersonFollowCount; i++)
            {
                MaskRect m = new MaskRect(x, y, w, h, i == 0 ? "人物本体" : ("跟随" + i), overlay.NewUid());
                m.Locked = i > 0;          // 跟随遮罩由程序摆放，不给拖动
                overlay.AddMask(m);
                personUids.Add(m.Uid);
            }
            followPerson = true;
            btnPerson77.Text = "关闭人物跟随";
            ApplyPersonFollow();           // 先拼成一个 2×2 方块（未走动时按默认方向排）
            Log("人物跟随：本体 " + w + "×" + h + " @(" + x + "," + y + ")，3 个跟随遮罩与本体同宽高、拼成 2×2 方块");
            if (!running) Log("提示：点「＋画遮罩」进入编辑态可拖动/缩放「人物本体」，跟随遮罩的宽高和位置会自动跟着变");
        }

        // 关闭跟随：保留现有遮罩（位置就是最后一次的落点），交回手动管理
        private void StopPersonFollow(string why)
        {
            followPerson = false;
            personUids.Clear();
            followDir = 0; lastXSign = 0; lastYSign = 0;
            dirAccX = dirAccY = axisAccX = axisAccY = 0;
            btnPerson77.Text = "人物跟随遮罩（1+3）";
            RefreshMaskList();
            Log(why);
        }

        private MaskRect FindMaskByUid(int uid)
        {
            for (int i = 0; i < overlay.Masks.Count; i++)
                if (overlay.Masks[i].Uid == uid) return overlay.Masks[i];
            return null;
        }

        // 每拼入一帧调用一次：记录 X/Y 轴变化、判断人物行进方向，再重排 3 个跟随遮罩
        private void UpdatePersonFollow(int dx, int dy)
        {
            if (!followPerson) return;
            if (personUids.Count < PersonFollowCount) { StopPersonFollow("人物跟随已停止（遮罩数量变了）"); return; }
            // 勾了「方向输入控制跟随遮罩」并且正在按方向键/摇杆：方向以输入为准，
            // 不让画面位移（匹配抖动）把它改回去。
            if (chkUseInput != null && chkUseInput.Checked && (dirX != 0 || dirY != 0)) return;
            if (dx == 0 && dy == 0) return;

            // ① 记录 X / Y 轴变化：累计走够 12px 才认一次，过滤匹配抖动
            axisAccX += dx;
            if (Math.Abs(axisAccX) >= 12) { lastXSign = axisAccX > 0 ? 1 : -1; axisAccX = 0; }
            axisAccY += dy;
            if (Math.Abs(axisAccY) >= 12) { lastYSign = axisAccY > 0 ? 1 : -1; axisAccY = 0; }

            // ② 判断主方向：两根轴谁累计位移大听谁的；累计满 24px 才改方向，避免刚起步/抖动时乱翻
            dirAccX += dx; dirAccY += dy;
            if (Math.Abs(dirAccX) >= 24 || Math.Abs(dirAccY) >= 24)
            {
                followDir = Math.Abs(dirAccX) >= Math.Abs(dirAccY)
                    ? (dirAccX > 0 ? DirRight : DirLeft)
                    : (dirAccY > 0 ? DirDown : DirUp);
                dirAccX = 0; dirAccY = 0;
            }
            ApplyPersonFollow();
        }

        // 重排：3 个跟随遮罩宽高永远 = 本体宽高，和本体一起拼成 2×2 方块
        //   本体在最前面；遮罩1 永远在正后方；遮罩2 在遮罩1 侧后方（哪一侧 = 上一次垂直轴的变化方向）；遮罩3 补角
        //   例：往上走 → 1 在正下方；上一次 X 向右走 → 2 在 1 左边；3 在 1 上方/本体左边，四块正好一个方块
        private const int DirUp = 1, DirDown = 2, DirLeft = 3, DirRight = 4;
        private void ApplyPersonFollow()
        {
            if (!followPerson || personUids.Count < PersonFollowCount) return;
            MaskRect lead = FindMaskByUid(personUids[0]);
            if (lead == null) { StopPersonFollow("人物本体遮罩被删除，跟随已停止"); return; }

            int w = Math.Max(4, lead.W), h = Math.Max(4, lead.H);
            bool moved = false;

            // ① 宽高同步（跟随遮罩没有自己的宽高，永远跟本体一致）
            for (int i = 1; i < PersonFollowCount; i++)
            {
                MaskRect m = FindMaskByUid(personUids[i]);
                if (m == null) continue;
                if (m.W != w || m.H != h) { m.W = w; m.H = h; moved = true; }
            }

            // ② 算 3 个跟随遮罩相对本体的偏移（未走动时默认按“向右走、上一次 Y 向下”排）
            int dir = followDir == 0 ? DirRight : followDir;
            int sx = lastXSign == 0 ? 1 : lastXSign;     // 上一次 X 轴变化：+1 向右，-1 向左
            int sy = lastYSign == 0 ? 1 : lastYSign;     // 上一次 Y 轴变化：+1 向下，-1 向上
            int px = -sx * w;      // 竖着走时，2/3 相对 1 的横向偏移（和上次 X 变化相反 → 落在上一段路的方向）
            int py = -sy * h;      // 横着走时，2/3 相对 1 的纵向偏移（和上次 Y 变化相反）
            int o1x = 0, o1y = 0, o2x = 0, o2y = 0, o3x = 0, o3y = 0;
            switch (dir)
            {
                case DirUp:    o1y = h;  o2x = px; o2y = h;  o3x = px; o3y = 0;  break;
                case DirDown:  o1y = -h; o2x = px; o2y = -h; o3x = px; o3y = 0;  break;
                case DirLeft:  o1x = w;  o2x = w;  o2y = py; o3x = 0;  o3y = py; break;
                default:       o1x = -w; o2x = -w; o2y = py; o3x = 0;  o3y = py; break;
            }
            moved |= SetFollowMask(1, lead.X + o1x, lead.Y + o1y);
            moved |= SetFollowMask(2, lead.X + o2x, lead.Y + o2y);
            moved |= SetFollowMask(3, lead.X + o3x, lead.Y + o3y);

            if (moved)
            {
                overlay.Redraw();
                FeedMasks();
            }
        }

        private bool SetFollowMask(int index, int x, int y)
        {
            MaskRect m = FindMaskByUid(personUids[index]);
            if (m == null) return false;
            if (m.X == x && m.Y == y) return false;
            m.X = x; m.Y = y;
            return true;
        }

        // 把遮罩（换算成采集区局部坐标）同步给引擎。遮罩会随人物移动而变化，所以只在真的变了才推
        private void FeedMasks()
        {
            Rectangle cap = overlay.Capture;
            if (cap.Width < 4 || cap.Height < 4) cap = new Rectangle(0, 0, overlay.ClientRect.Width, overlay.ClientRect.Height);
            List<MaskRect> list = new List<MaskRect>();
            StringBuilder sig = new StringBuilder();
            for (int i = 0; i < overlay.Masks.Count; i++)
            {
                MaskRect m = overlay.Masks[i];
                list.Add(new MaskRect(m.X - cap.X, m.Y - cap.Y, m.W, m.H, m.Name, m.Uid));
                sig.Append(m.X).Append(',').Append(m.Y).Append(',').Append(m.W).Append(',').Append(m.H).Append(';');
            }
            string s = sig.ToString();
            if (s == lastMaskSig) return;
            lastMaskSig = s;
            lock (lockObj) stitcher.SetMasks(list);
        }

        // ===================== 方向输入（键盘 / 手柄）=====================
        // 只读：键盘用 GetAsyncKeyState 轮询（游戏窗口有焦点时也能读到），手柄用 XInput 轮询。
        // 不装键盘钩子、不注册 Raw Input、不注入、不拦截——不会影响游戏本身收到的按键。
        // 读到的方向用来排布「人物跟随遮罩」的 2×2 方块朝向。
        private void StartInput()
        {
            padTimer = new System.Windows.Forms.Timer();
            padTimer.Interval = 15;
            padTimer.Tick += delegate { PollInput(); };
            padTimer.Start();
        }

        private bool AsyncDown(int vk) { return (Native.GetAsyncKeyState(vk) & 0x8000) != 0; }

        private void PollInput()
        {
            if (padBox == null || padBox.IsDisposed) return;
            int dx = 0, dy = 0;
            if (AsyncDown(0x57)) dy -= 1;      // W
            if (AsyncDown(0x53)) dy += 1;      // S
            if (AsyncDown(0x41)) dx -= 1;      // A
            if (AsyncDown(0x44)) dx += 1;      // D
            if (AsyncDown(0x26)) dy -= 1;      // ↑
            if (AsyncDown(0x28)) dy += 1;      // ↓
            if (AsyncDown(0x25)) dx -= 1;      // ←
            if (AsyncDown(0x27)) dx += 1;      // →
            for (int i = 0; i < 4; i++)
            {
                bool on = dirVk[i] != 0 ? AsyncDown(dirVk[i]) : (dirPad[i] != 0 && PadHas(dirPad[i]));
                if (!on) continue;
                if (i == 0) dy -= 1; else if (i == 1) dy += 1;
                else if (i == 2) dx -= 1; else dx += 1;
            }

            XInput.STATE st;
            if (XInput.TryGetState(out st))
            {
                ushort b = st.Gamepad.wButtons;
                if ((b & 0x0001) != 0) dy -= 1;       // 十字键上
                if ((b & 0x0002) != 0) dy += 1;       // 下
                if ((b & 0x0004) != 0) dx -= 1;       // 左
                if ((b & 0x0008) != 0) dx += 1;       // 右
                if (st.Gamepad.sThumbLY > 14000) dy -= 1;
                if (st.Gamepad.sThumbLY < -14000) dy += 1;
                if (st.Gamepad.sThumbLX < -14000) dx -= 1;
                if (st.Gamepad.sThumbLX > 14000) dx += 1;
                if (capDir >= 0 && b != 0)
                {
                    dirPad[capDir] = b; dirVk[capDir] = 0; capDir = -1;
                    RefreshInputText();
                }
            }

            int nx = Math.Sign(dx), ny = Math.Sign(dy);
            int hot = ny < 0 ? 0 : ny > 0 ? 1 : nx < 0 ? 2 : nx > 0 ? 3 : -1;
            if (hot != padHot) { padHot = hot; padBox.Invalidate(); }
            // 扫描用的 4 个方向「待扫描」标志：按着哪个方向就把它置 1（引擎匹配到后置 0，这里每 15ms 再按回去）。
            // 不勾「方向输入控制跟随遮罩」也照样生效——方向输入始终决定扫描哪些方向。
            if (nx != 0 || ny != 0) stitcher.MarkDirectionPressed(nx, ny);
            if (nx != dirX || ny != dirY)
            {
                dirX = nx; dirY = ny;
                RefreshInputText();
                ApplyInputDirection();
            }
            PushInputHint();
        }

        // 把方向提示（hintX, hintY）交给拼接引擎，只用于日志显示与旧接口兼容：
        // 勾了「方向输入控制跟随遮罩」时，按住的方向原样传；松开后 450ms 内沿用最后的方向；
        // 没勾 / 超时 → 传 (0,0)。扫描用哪条射线只看 4 个「待扫描」标志（见 MarkDirectionPressed）。
        private void PushInputHint()
        {
            int hx = 0, hy = 0;
            if (chkUseInput != null && chkUseInput.Checked)
            {
                if (dirX != 0 || dirY != 0)
                {
                    lastInputX = dirX; lastInputY = dirY; lastInputTick = Environment.TickCount;
                    hx = dirX; hy = dirY;
                }
                else if ((lastInputX != 0 || lastInputY != 0) && unchecked(Environment.TickCount - lastInputTick) < InputMemoryMs)
                {
                    hx = lastInputX; hy = lastInputY;
                }
            }
            if (hx == hintX && hy == hintY) return;
            hintX = hx; hintY = hy;
            lock (lockObj) stitcher.SetInputDirection(hx, hy);
        }

        // 输入方向 → 跟随遮罩的排布方向（本体在前，跟随者往"来路"方向铺）
        private void ApplyInputDirection()
        {
            if (!chkUseInput.Checked || !followPerson) return;
            if (dirX == 0 && dirY == 0) return;
            int d = dirY != 0 ? (dirY < 0 ? DirUp : DirDown) : (dirX < 0 ? DirLeft : DirRight);
            if (dirX != 0) lastXSign = dirX;
            if (dirY != 0) lastYSign = dirY;
            followDir = d;
            dirAccX = dirAccY = 0; axisAccX = axisAccY = 0;
            ApplyPersonFollow();
        }

        private void RefreshInputText()
        {
            if (lblInput == null) return;
            if (capDir >= 0)
            {
                lblInput.Text = "请按键盘或手柄上的「" + DirName[capDir] + "」键";
                return;
            }
            string cur = "";
            if (dirY < 0) cur = "上"; else if (dirY > 0) cur = "下";
            else if (dirX < 0) cur = "左"; else if (dirX > 0) cur = "右";
            lblInput.Text = cur.Length > 0
                ? ("当前方向：" + cur + (chkUseInput.Checked ? "（跟随遮罩已按此方向排布）" : ""))
                : "默认 WASD / 方向键 / 手柄十字键 + 左摇杆。点某一瓣可改绑，右键清除。";
        }

        // 十字界面的 5 块（0上 1下 2左 3右 4中心），几何和命中判定共用同一套坐标
        private Rectangle[] PadLobes()
        {
            int w = padBox.ClientSize.Width, h = padBox.ClientSize.Height;
            int cx = w / 2, cy = h / 2;
            Rectangle[] r = new Rectangle[5];
            r[0] = new Rectangle(cx - 23, cy - 52, 46, 34);
            r[1] = new Rectangle(cx - 23, cy + 18, 46, 34);
            r[2] = new Rectangle(cx - 58, cy - 17, 34, 46);
            r[3] = new Rectangle(cx + 24, cy - 17, 34, 46);
            r[4] = new Rectangle(cx - 23, cy - 17, 46, 34);
            return r;
        }

        private int LobeAt(Point p)
        {
            Rectangle[] r = PadLobes();
            for (int i = 0; i < 4; i++)
            {
                Rectangle rr = r[i]; rr.Inflate(3, 3);
                if (rr.Contains(p)) return i;
            }
            return -1;
        }

        private void OnPadMouseDown(MouseEventArgs e)
        {
            int i = LobeAt(e.Location);
            if (i < 0) return;
            if (e.Button == MouseButtons.Right)
            {
                dirVk[i] = 0; dirPad[i] = 0; capDir = -1;
                Log("已清除「" + DirName[i] + "」的自定义绑定（仍可用 WASD / 方向键 / 手柄）");
                RefreshInputText(); padBox.Invalidate();
                return;
            }
            capDir = i;
            RefreshInputText(); padBox.Invalidate();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (capDir >= 0)
            {
                dirVk[capDir] = e.KeyValue; dirPad[capDir] = 0;
                Log("「" + DirName[capDir] + "」绑定到键盘 " + ((Keys)e.KeyValue));
                capDir = -1;
                RefreshInputText(); padBox.Invalidate();
                e.SuppressKeyPress = true;
                return;
            }
            base.OnKeyDown(e);
        }

        private bool PadHas(ushort mask)
        {
            XInput.STATE st;
            if (!XInput.TryGetState(out st)) return false;
            return (st.Gamepad.wButtons & mask) != 0;
        }

        private static GraphicsPath RoundRect(Rectangle r, int radius)
        {
            GraphicsPath p = new GraphicsPath();
            int d = radius * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        private void DrawPad(Graphics g)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(padBox.BackColor);
            Rectangle[] r = PadLobes();
            string[] glyph = { "▲", "▼", "◀", "▶" };
            using (Font f = new Font("Microsoft YaHei UI", 10f))
            using (Font fs = new Font("Microsoft YaHei UI", 7f))
            using (StringFormat sf = new StringFormat())
            {
                sf.Alignment = StringAlignment.Center;
                sf.LineAlignment = StringAlignment.Center;
                for (int i = 0; i < 4; i++)
                {
                    bool hot = padHot == i;
                    using (GraphicsPath p = RoundRect(r[i], 7))
                    {
                        using (SolidBrush b = new SolidBrush(hot ? Color.FromArgb(205, 30, 30) : Color.FromArgb(45, 49, 56)))
                            g.FillPath(b, p);
                        using (Pen pen = new Pen(hot ? Color.FromArgb(255, 130, 130) : Color.FromArgb(72, 80, 94), 1))
                            g.DrawPath(pen, p);
                    }
                    using (SolidBrush tb = new SolidBrush(hot ? Color.White : Color.FromArgb(190, 200, 214)))
                        g.DrawString(glyph[i], f, tb, r[i], sf);
                    string tag = dirVk[i] != 0 ? ((Keys)dirVk[i]).ToString() : (dirPad[i] != 0 ? "手柄" : "");
                    if (tag.Length > 0)
                        using (SolidBrush tb2 = new SolidBrush(Color.FromArgb(120, 200, 230)))
                            g.DrawString(tag, fs, tb2, new RectangleF(r[i].X, r[i].Bottom - 14, r[i].Width, 12), sf);
                }
                using (GraphicsPath p = RoundRect(r[4], 7))
                {
                    using (SolidBrush b = new SolidBrush(Color.FromArgb(36, 40, 47)))
                        g.FillPath(b, p);
                    using (Pen pen = new Pen(Color.FromArgb(72, 80, 94), 1))
                        g.DrawPath(pen, p);
                }
                if (dirX != 0 || dirY != 0)
                    using (SolidBrush b = new SolidBrush(Color.FromArgb(235, 60, 60)))
                        g.FillEllipse(b, r[4].X + r[4].Width / 2 - 4, r[4].Y + r[4].Height / 2 - 4, 8, 8);
            }
        }

        private class PadBox : Panel
        {
            public PadBox()
            {
                SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint |
                         ControlStyles.UserPaint, true);
            }
        }

        
        // ---------- 覆盖层显示/隐藏 ----------
        private void ToggleOverlay()
        {
            SetOverlayVisible(overlayHidden);
        }

        private void SetOverlayVisible(bool show)
        {
            overlayHidden = !show;
            overlay.SetSuppressed(overlayHidden);      // 采集进行中也立即生效
            btnOverlay.Text = overlayHidden ? "显示覆盖层" : "隐藏覆盖层";
            if (overlayHidden) Log(running ? "覆盖层已隐藏（采集照常，只是看不到红框/橙框）" : "覆盖层已隐藏（采集不受影响，仍能正常抓屏）");
            else Log(running ? "覆盖层已显示（采集时每次抓屏会瞬间隐藏再恢复，所以会闪烁）" : "覆盖层已显示");
        }

        private void OnStart()
        {
            if (running) return;
            if (curHwnd == IntPtr.Zero || !Native.IsWindow(curHwnd)) { MessageBox.Show("请先选择有效窗口"); return; }
            ApplyParams();
            lock (lockObj) { stitcher.Reset(); }

            Rectangle cap = overlay.Capture;
            if (cap.Width < 4 || cap.Height < 4) cap = new Rectangle(0, 0, overlay.ClientRect.Width, overlay.ClientRect.Height);
            int maskCount = overlay.Masks.Count;
            // 遮罩会随人物跟随实时变化，这里只做一次初始同步，之后每帧变了再推
            lastMaskSig = "";
            FeedMasks();
            int sample = (int)numSample.Value;
            IntPtr hwnd = curHwnd;

            // 探针总数 = 粗扫(N+4) + 细扫(50N)。先测本机逐点取色速度：
            // 太慢（远程桌面/虚拟显卡常见）就自动退回"整帧一次抓 + 从内存取探针"，避免更慢。
            int probeTotal = stitcher.ProbeTotal;
            bool useSparse = ScreenFrameSource.CalibrateSparse(probeTotal);

            // 采集期间不再关闭覆盖层：保持显示，每次抓屏前 HideForGrab / 抓完 ShowAfterGrab（会闪烁）。
            // 用户点过「隐藏覆盖层」则维持整段隐藏，不闪烁。
            if (overlayHidden) overlay.SetSuppressed(true);
            Log(overlayHidden
                ? "覆盖层当前为隐藏状态：采集期间不显示（可随时点「显示覆盖层」）"
                : "采集期间覆盖层保持显示：抓屏瞬间自动隐藏、抓完立刻恢复（会闪烁），方便观察人物遮罩与跟随");

            canvas.ClearCanvas();
            running = true;
            btnStart.Enabled = false; btnStop.Enabled = true; btnSave.Enabled = false;
            btnRefresh.Enabled = false; cboWin.Enabled = false;

            worker = new Thread(delegate()
            {
                // 按真实时间采样：sample 是"按 60fps 折算的帧间隔"，9 帧 = 150ms ≈ 6.67 次/秒。
                // 旧版用 clock%sample + Sleep(28) 会被拼接耗时拖慢，实际只有约 3~4 次/秒。
                long intervalMs = Math.Max(16, (long)Math.Round(1000.0 * sample / 60.0));
                System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
                long nextAt = intervalMs;
                long lastSampleAt = 0;   // 上一次采样开始时刻（用于算真实间隔）
                int sampled = 0;
                try
                {
                    while (running)
                    {
                        long remain = nextAt - sw.ElapsedMilliseconds;
                        if (remain > 0) { Thread.Sleep((int)Math.Min(remain, 50)); continue; }
                        long t0 = sw.ElapsedMilliseconds;
                        long waitMs = lastSampleAt == 0 ? 0 : t0 - lastSampleAt;
                        lastSampleAt = t0;
                        nextAt = t0 + intervalMs;  // 以实际采样时刻为基准，避免漂移
                        sampled++;
                        if (!Native.IsWindow(hwnd)) { BeginInvoke(new Action(delegate { Log("目标窗口已关闭，采集停止"); })); break; }
                        Rectangle cr = Native.GetClientScreenRect(hwnd);
                        int gx = cr.X + cap.X, gy = cr.Y + cap.Y;
                        int gw = Math.Min(cap.Width, cr.Width - cap.X), gh = Math.Min(cap.Height, cr.Height - cap.Y);
                        if (gw < 4 || gh < 4) { Thread.Sleep(120); continue; }

                        StitchStats st = null;
                        byte[] export = null; int ew = 0, eh = 0; int ex = 0, ey = 0;
                        long tGrab = 0, tRgb = 0, tExport = 0, tBitmap = 0;
                        // 抓屏前把覆盖层藏起来（否则红框/橙框会被拍进地图），抓完立刻恢复显示。
                        // 所以采集时覆盖层会闪烁——这是有意的，方便肉眼盯人物遮罩和跟随算法。
                        bool flick = !overlayHidden;
                        if (flick) overlay.HideForGrab();
                        try
                        {
                            lock (lockObj)
                            {
                                System.Diagnostics.Stopwatch seg = System.Diagnostics.Stopwatch.StartNew();
                                ScreenFrameSource src = new ScreenFrameSource(gx, gy, gw, gh);
                                src.UseSparse = useSparse;
                                st = stitcher.AddFrame(src);
                                tGrab = st.GrabMs + st.FullGrabMs;
                                tRgb = 0;
                                seg.Restart();
                                if (st.Placed)
                                {
                                    export = stitcher.ExportRgb(out ew, out eh);
                                    tExport = seg.ElapsedMilliseconds;
                                    ex = stitcher.LastExportX; ey = stitcher.LastExportY;
                                }
                            }
                        }
                        finally { if (flick && !overlayHidden) overlay.ShowAfterGrab(); }
                        System.Diagnostics.Stopwatch segB = System.Diagnostics.Stopwatch.StartNew();
                        Bitmap viewBmp = export != null ? WindowUtil.RgbToBitmap(export, ew, eh) : null;
                        tBitmap = segB.ElapsedMilliseconds;

                        st.GrabMs = tGrab; st.RgbMs = tRgb; st.ExportMs = tExport; st.BitmapMs = tBitmap;
                        st.WaitMs = waitMs;
                        st.TotalMs = sw.ElapsedMilliseconds - t0;
                        st.Stamp = DateTime.Now;
                        StitchStats stCopy = st;
                        int exx = ex, eyy = ey;
                        BeginInvoke(new Action(delegate { OnFrame(stCopy, viewBmp, exx, eyy); }));
                    }
                }
                catch (Exception ex2)
                {
                    BeginInvoke(new Action(delegate { Log("采集异常：" + ex2.Message); }));
                }
                BeginInvoke(new Action(delegate { WorkerDone(); }));
            });
            worker.IsBackground = true;
            worker.Start();
            Log("开始采集：每 " + sample + " 帧采一次(按60fps) → 间隔 " +
                Math.Max(16, (long)Math.Round(1000.0 * sample / 60.0)) + "ms / 约 " +
                (1000.0 / Math.Max(16, (long)Math.Round(1000.0 * sample / 60.0))).ToString("F1") +
                " 次每秒，遮罩=" + maskCount + "个");
            Log("抓屏模式：" + (useSparse
                ? ("只抓探针 " + probeTotal + " 点（粗扫" + (int)numProbe.Value + "+4，细扫" + (int)numProbe.Value * stitcher.FineMultiple + "）")
                : "整帧一次抓取（本机逐点取色太慢，探针改为从整帧内存里取）"));
        }

        private void OnFrame(StitchStats st, Bitmap bmp, int ex, int ey)
        {
            if (st.FrameIndex == 0)
                Log("帧边缘黑边自动裁除：左" + st.TrimL + " 右" + st.TrimR + " 上" + st.TrimT + " 下" + st.TrimB +
                    " px（不参与匹配、不写入画布）");
            // 人物跟随：本体不动，后面 3 个遮罩沿轨迹拖着走
            if (st.Placed && followPerson) UpdatePersonFollow(st.DX, st.DY);

            // 视野红框每帧都更新（含未匹配帧），保证持续跟随镜头
            canvas.ViewRect = new Rectangle(st.ViewX, st.ViewY, st.ViewW, st.ViewH);
            canvas.HasView = true;
            if (st.Placed && bmp != null)
            {
                canvas.SetImage(bmp, ex, ey);   // 内部会按"画布自动缩放"规则重算缩放
                // 未勾自动缩放时：视野移出可视区就自动平移视图让红框始终可见（自动缩放时整图可见，无需跟随）
                canvas.FollowView();
            }
            string color = st.Placed ? "#8ce99a" : "#e8998c";
            lblStat.Text = "帧#" + st.FrameIndex + (st.Placed ? " 已拼入" : " 未匹配") +
                "  偏移=(" + st.DX + "," + st.DY + ")  命中=" + (st.FineRatio * 100).ToString("F1") + "%\n" +
                "细扫=" + st.FineHits + "/" + st.FineTotal + "  冲突=" + st.ConflictPx + "\n" +
                "画布=" + st.CanvasW + "x" + st.CanvasH + "  已拼=" + stitcher.CoveredCount + "px";

            // 每次采样都输出：戳(毫秒) + 间隔 + 结果 + 各阶段耗时
            string line = "#" + st.FrameIndex + " " + (st.Placed ? "拼入" : "跳过") +
                " offset=(" + st.DX + "," + st.DY + ") 命中=" + (st.FineRatio * 100).ToString("F1") + "%" +
                " | 画面" + st.ViewW + "x" + st.ViewH + " 画布" + st.CanvasW + "x" + st.CanvasH +
                " | 间隔" + st.WaitMs + "ms 探针抓取" + st.GrabMs + "ms 粗扫" + st.CoarseMs + "ms(" + st.Tested + "候选)" +
                " 细扫" + st.FineMs + "ms(" + st.FineHits + "/" + st.FineTotal + ")" +
                " 整帧抓取" + st.FullGrabMs + "ms 写入" + st.WriteMs + "ms" +
                " 探针" + st.Probes + "+" + st.FineProbes + " 模式" + st.ScanMode + " 输入(" + hintX + "," + hintY + ") 待扫" + stitcher.PendingDirText() +
                (st.Placed ? (" 微调(" + st.RefineDX + "," + st.RefineDY + ") 稠密" + (st.RefineRatio * 100).ToString("F1") + "%") : "") +
                " 导出" + st.ExportMs + "ms 位图" + st.BitmapMs + "ms 合计" + st.TotalMs + "ms" +
                (st.Placed ? "" : " 原因:" + st.Reason);
            LogSample(line);
        }

        private void WorkerDone()
        {
            running = false;
            btnStart.Enabled = true; btnStop.Enabled = false; btnSave.Enabled = true;
            btnRefresh.Enabled = true; cboWin.Enabled = true;
            // 采集结束，按用户之前的选择恢复覆盖层
            overlay.SetSuppressed(overlayHidden);
            btnOverlay.Text = overlayHidden ? "显示覆盖层" : "隐藏覆盖层";
            Log("采集已停止");
        }

        private void OnStop()
        {
            running = false;
            btnStop.Enabled = false;
        }

        private void OnSave()
        {
            int w, h;
            byte[] rgb;
            lock (lockObj) rgb = stitcher.ExportRgb(out w, out h);
            if (rgb == null) { MessageBox.Show("画布为空，无可保存内容"); return; }
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "PNG 图片 (*.png)|*.png";
            dlg.FileName = "map.png";
            dlg.InitialDirectory = AppDomain.CurrentDomain.BaseDirectory;
            if (dlg.ShowDialog() != DialogResult.OK) return;
            try
            {
                using (Bitmap bmp = WindowUtil.RgbToBitmap(rgb, w, h)) bmp.Save(dlg.FileName, ImageFormat.Png);
                Log("已保存：" + dlg.FileName);
            }
            catch (Exception ex) { MessageBox.Show("保存失败：" + ex.Message); }
        }

        private void ApplyParams()
        {
            stitcher.ColorTol = (int)numTol.Value;
            stitcher.MaxOffset = (int)numMaxOff.Value;
            stitcher.ProbeCount = (int)numProbe.Value;
            stitcher.FineMultiple = (int)numFineMult.Value;
            stitcher.RelaxRatioX = (double)numFitX.Value / 100.0;
            stitcher.RelaxRatioY = (double)numFitY.Value / 100.0;
            stitcher.HasRipple = chkRipple.Checked;
            // 横向/纵向拟合% 只在「存在水波」勾选（宽限拟合启用）时有意义
            numFitX.Enabled = chkRipple.Checked;
            numFitY.Enabled = chkRipple.Checked;
            ApplyCanvasMode();
        }

        // “画布自动缩放”复选框：勾=整张画布可见；不勾=镜头宽度恒为画布宽度的 1/2
        private void ApplyCanvasMode()
        {
            canvas.SetAutoFit(chkAutoFit.Checked);     // 切换复选框 = 放弃手动缩放，回到自动规则
        }

        // 界面日志 + 按次落盘的文本日志（logs\run_时间.log），方便出问题时整份发出来
        private StreamWriter logFile;
        private string logPath = "";

        private void AppendLogLine(string line)
        {
            txtLog.AppendText(line + "\r\n");
            try
            {
                if (logFile == null)
                {
                    string dir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "logs");
                    Directory.CreateDirectory(dir);
                    logPath = Path.Combine(dir, "run_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".log");
                    logFile = new StreamWriter(logPath, true, new UTF8Encoding(false));
                    logFile.AutoFlush = true;
                }
                logFile.WriteLine(line);
            }
            catch { }
        }

        private void Log(string msg)
        {
            string line = DateTime.Now.ToString("HH:mm:ss") + "  " + msg;
            AppendLogLine(line);
        }

        // 毫秒级时间戳的采样日志（每行一次采样，含各阶段耗时）
        private void LogSample(string msg)
        {
            string line = DateTime.Now.ToString("HH:mm:ss.fff") + "  " + msg;
            AppendLogLine(line);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            try { if (padTimer != null) { padTimer.Stop(); padTimer.Dispose(); padTimer = null; } } catch { }
            running = false;
            if (worker != null && worker.IsAlive) worker.Join(1500);
            try { if (logFile != null) { logFile.Flush(); logFile.Dispose(); logFile = null; } } catch { }
            if (overlay != null) { overlay.Detach(); overlay.Close(); overlay.Dispose(); }
            base.OnFormClosing(e);
        }
    }

    // =======================================================================
    //  程序入口 + 自检
    // =======================================================================
    internal static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            try { Native.SetProcessDPIAware(); } catch { }
            if (args.Length > 0 && args[0] == "--selftest")
            {
                string result = SelfTest.Run();
                string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "selftest_result.txt");
                File.WriteAllText(path, result, Encoding.UTF8);
                Console.WriteLine(result);
                return;
            }
            if (args.Length > 0 && args[0] == "--bench")
            {
                string result = Bench.Run();
                string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "bench_result.txt");
                File.WriteAllText(path, result, Encoding.UTF8);
                Console.WriteLine(result);
                return;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }
    }

    internal static class SelfTest
    {
        public static string Run()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("=== MapStitcher 自检 ===");
            try
            {
                int W = 480, H = 320, fw = 200, fh = 150;
                // 非周期纹理地图
                Random rnd = new Random(7);
                byte[] world = new byte[W * H * 3];
                int[,] coarse = new int[H / 20 + 2, W / 20 + 2];
                for (int y = 0; y < coarse.GetLength(0); y++)
                    for (int x = 0; x < coarse.GetLength(1); x++) coarse[y, x] = rnd.Next(256);
                for (int y = 0; y < H; y++)
                    for (int x = 0; x < W; x++)
                    {
                        int v = coarse[y / 20, x / 20];
                        int i = (y * W + x) * 3;
                        world[i] = (byte)v;
                        world[i + 1] = (byte)((v + 17) % 256);
                        world[i + 2] = (byte)((v + 29) % 256);
                    }

                Stitcher st = new Stitcher();
                st.ColorTol = 24; st.MaxOffset = 20; st.MinOverlap = 800;
                st.SetMasks(new List<MaskRect> {
                    new MaskRect(fw/2-22, fh/2-32, 44, 64, "人物", 1) });

                int placed = 0, total = 0;
                int step = 12;
                int dir = 1;
                int prevX = -1, prevY = -1;
                for (int y = 0; y <= H - fh; y += step)
                {
                    int xStart = dir == 1 ? 0 : W - fw;
                    int xEnd = dir == 1 ? W - fw : 0;
                    int xStep = dir == 1 ? step : -step;
                    for (int x = xStart; dir == 1 ? x <= xEnd : x >= xEnd; x += xStep)
                    {
                        byte[] frame = new byte[fw * fh * 3];
                        for (int fy = 0; fy < fh; fy++)
                            for (int fx = 0; fx < fw; fx++)
                            {
                                int si = ((y + fy) * W + (x + fx)) * 3;
                                int di = (fy * fw + fx) * 3;
                                bool inMask = fx >= fw/2-22 && fx < fw/2+22 && fy >= fh/2-32 && fy < fh/2+32;
                                if (inMask) { frame[di] = 230; frame[di+1] = 20; frame[di+2] = 20; }
                                else { frame[di] = world[si]; frame[di+1] = world[si+1]; frame[di+2] = world[si+2]; }
                            }
                        // 模拟玩家按方向键：这一帧相对上一帧往哪走，就把那个方向的「待扫描」标志置 1
                        if (prevX >= 0) st.MarkDirectionPressed(Math.Sign(x - prevX), Math.Sign(y - prevY));
                        prevX = x; prevY = y;
                        StitchStats s = st.AddFrame(frame, fw, fh);
                        total++;
                        if (s.Placed) placed++;
                    }
                    dir *= -1;
                }

                int ew, eh;
                byte[] export = st.ExportRgb(out ew, out eh);
                sb.AppendLine("路径帧数: " + total + ", 成功拼入: " + placed +
                    " (" + (placed * 100 / total) + "%)");
                sb.AppendLine("导出尺寸: " + ew + "x" + eh + " (期望约 " + W + "x" + H + ")");

                int ok = 0, tot = 0;
                byte[] cv = st.GetCanvas();
                int cw = st.CanvasWidth, cch = st.CanvasHeight;
                int ox = st.OriginX, oy = st.OriginY;
                // 帧边缘 EdgeTrim 像素不参与匹配也不写入画布（裁掉窗口边框黑线），所以只比 [trim .. W-trim) 内的像素
                int tr = st.EdgeTrim;
                for (int my = tr; my < H - tr; my += 6)
                    for (int mx = tr; mx < W - tr; mx += 6)
                    {
                        // 地图坐标 -> 画布坐标 = 地图 - origin
                        int cx = mx - ox, cy = my - oy;
                        if (cx >= 0 && cy >= 0 && cx < cw && cy < cch)
                        {
                            tot++;
                            int ci = (cy * cw + cx) * 3;
                            int wi = (my * W + mx) * 3;
                            if (ci + 2 < cv.Length &&
                                Math.Abs(cv[ci] - world[wi]) <= 24 &&
                                Math.Abs(cv[ci+1] - world[wi+1]) <= 24 &&
                                Math.Abs(cv[ci+2] - world[wi+2]) <= 24) ok++;
                        }
                    }
                sb.AppendLine("像素一致性: " + ok + "/" + tot + " = " + (tot > 0 ? ok * 100 / tot : 0) + "%");

                // 斜向走位：横、竖两个方向标志都置 1 → 顺带扫对角射线
                Stitcher sd = new Stitcher();
                sd.ColorTol = 24; sd.MaxOffset = 60; sd.MinOverlap = 800; sd.ProbeCount = 10;
                sd.SetMasks(new List<MaskRect> {
                    new MaskRect(fw/2-22, fh/2-32, 44, 64, "人物", 1) });
                int diagOk = 0, diagTotal = 0;
                string diagFail = "";
                for (int k = 0; k < 8; k++)
                {
                    int mx0 = k * 30, my0 = k * 24;   // X/Y 每帧同时移动
                    byte[] frame = new byte[fw * fh * 3];
                    for (int fy = 0; fy < fh; fy++)
                        for (int fx = 0; fx < fw; fx++)
                        {
                            int si = ((my0 + fy) * W + (mx0 + fx)) * 3;
                            int di = (fy * fw + fx) * 3;
                            bool inMask = fx >= fw/2-22 && fx < fw/2+22 && fy >= fh/2-32 && fy < fh/2+32;
                            if (inMask) { frame[di] = 230; frame[di+1] = 20; frame[di+2] = 20; }
                            else { frame[di] = world[si]; frame[di+1] = world[si+1]; frame[di+2] = world[si+2]; }
                        }
                    if (k > 0) sd.MarkDirectionPressed(1, 1);   // 斜着走：右 + 下
                    StitchStats ds = sd.AddFrame(frame, fw, fh);
                    diagTotal++;
                    if (ds.Placed && ds.PX == 128 + mx0 && ds.PY == 128 + my0) diagOk++;
                    else diagFail += "#" + k + "(" + ds.PX + "," + ds.PY + "/" + ds.ScanMode + ") ";
                }
                sb.AppendLine("斜向走位: " + diagOk + "/" + diagTotal + " 帧落位正确（右+下双方向标志→对角射线）" +
                    (diagFail.Length > 0 ? " 失败: " + diagFail : ""));
                sb.AppendLine(export != null ? "自检通过（有导出图）" : "自检失败（无导出图）");
            }
            catch (Exception ex)
            {
                sb.AppendLine("自检异常: " + ex.ToString());
            }
            return sb.ToString();
        }
    }

    // 大画面性能基准：模拟用户实际尺寸，测量新算法每帧耗时
    internal static class Bench
    {
        public static string Run()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("=== 大画面性能基准（画面 1136x729）===");
            int W = 1600, H = 1000, fw = 1136, fh = 729;
            Random rnd = new Random(11);
            byte[] world = new byte[W * H * 3];
            for (int y = 0; y < H; y++)
                for (int x = 0; x < W; x++)
                {
                    int v = ((x / 57) * 7 + (y / 49) * 13 + rnd.Next(0, 3)) % 256;
                    int i = (y * W + x) * 3;
                    world[i] = (byte)v;
                    world[i + 1] = (byte)((v * 3 + 17) % 256);
                    world[i + 2] = (byte)((v * 5 + 29) % 256);
                }

            Stitcher st = new Stitcher();
            st.ColorTol = 30; st.MaxOffset = 240; st.MinOverlap = 400; st.ProbeCount = 10;
            st.SetMasks(new List<MaskRect> {
                new MaskRect(fw/2-200, fh/2-170, 400, 340, "人物队伍", 1) });

            int step = 90, placed = 0, total = 0;
            long sumCoarse = 0, sumFine = 0, sumWrite = 0, sumEngine = 0;
            int maxEngine = 0;
            System.Diagnostics.Stopwatch swTotal = System.Diagnostics.Stopwatch.StartNew();
            int prevSx = -1, prevSy = -1;
            int rowDir = 1;
            int maxSx = ((W - fw) / step) * step;
            for (int sy = 0; sy + fh <= H; sy += step)
            {
                // 蛇形走位：一行往右，下一行接着从右端往左（模拟玩家来回走，不瞬移）
                for (int k = 0; k * step <= maxSx; k++)
                {
                    int sx = rowDir == 1 ? k * step : maxSx - k * step;
                    byte[] frame = new byte[fw * fh * 3];
                    for (int fy = 0; fy < fh; fy++)
                        Array.Copy(world, ((sy + fy) * W + sx) * 3, frame, fy * fw * 3, fw * 3);
                    if (prevSx >= 0) st.MarkDirectionPressed(Math.Sign(sx - prevSx), Math.Sign(sy - prevSy));
                    prevSx = sx; prevSy = sy;
                    StitchStats s = st.AddFrame(frame, fw, fh);
                    total++;
                    if (s.Placed) placed++;
                    sumCoarse += s.CoarseMs; sumFine += s.FineMs;
                    sumWrite += s.WriteMs; sumEngine += s.EngineMs;
                    if (s.EngineMs > maxEngine) maxEngine = (int)s.EngineMs;
                }
                rowDir = -rowDir;
            }
            swTotal.Stop();
            sb.AppendLine("帧数: " + total + " 拼入: " + placed);
            sb.AppendLine("总耗时: " + swTotal.ElapsedMilliseconds + "ms");
            sb.AppendLine("平均每帧: " + (total > 0 ? swTotal.ElapsedMilliseconds / total : 0) + "ms");
            sb.AppendLine("--- 引擎分解(平均) ---");
            sb.AppendLine("粗扫: " + (total > 0 ? sumCoarse / total : 0) + "ms");
            sb.AppendLine("细扫: " + (total > 0 ? sumFine / total : 0) + "ms");
            sb.AppendLine("写入: " + (total > 0 ? sumWrite / total : 0) + "ms");
            sb.AppendLine("引擎合计: " + (total > 0 ? sumEngine / total : 0) + "ms  峰值: " + maxEngine + "ms");
            sb.AppendLine("目标(150ms间隔/6.7次每秒): " + (sumEngine / Math.Max(1,total) < 150 ? "达标" : "未达标"));
            return sb.ToString();
        }
    }
}
