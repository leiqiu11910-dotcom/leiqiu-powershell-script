using System;
using System.Runtime.InteropServices;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace ScreenshotTool
{
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    public static class NativeMethods
    {
        public const int WM_HOTKEY = 0x0312;
        public const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;
        public const uint MOD_ALT = 0x1;
        public const uint MOD_CONTROL = 0x2;
        public const uint MOD_SHIFT = 0x4;
        public const uint MOD_WIN = 0x8;
        public const uint MOD_NOREPEAT = 0x4000;

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool SetProcessDPIAware();

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnregisterHotKey(IntPtr hWnd, int id);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT rect);

        [DllImport("dwmapi.dll")]
        public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out RECT pvAttribute, int cbAttribute);

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern short GetKeyState(int nVirtKey);

        [DllImport("user32.dll")]
        public static extern bool DestroyIcon(IntPtr hIcon);
    }

    public class HotkeyEventArgs : EventArgs
    {
        public int Id { get; private set; }
        public HotkeyEventArgs(int id) { Id = id; }
    }

    /// <summary>隐藏消息窗：接收 WM_HOTKEY，抛 HotkeyPressed 事件。永不显示、永不抢焦点。</summary>
    public class HotkeyForm : Form
    {
        private class HotkeyDef
        {
            public int Id;
            public uint Mods;
            public uint Vk;
        }

        private List<HotkeyDef> _defs = new List<HotkeyDef>();

        public event EventHandler<HotkeyEventArgs> HotkeyPressed;

        public HotkeyForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Location = new Point(-32000, -32000);
            Size = new Size(0, 0);
        }

        // 永远不可见
        protected override void SetVisibleCore(bool value)
        {
            base.SetVisibleCore(false);
        }

        // WS_EX_NOACTIVATE：窗口永不激活，保证「截当前窗口」热键触发时前台仍是目标窗口
        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000;
                return cp;
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            foreach (HotkeyDef d in _defs)
                NativeMethods.RegisterHotKey(this.Handle, d.Id, d.Mods | NativeMethods.MOD_NOREPEAT, d.Vk);
        }

        protected override void OnHandleDestroyed(EventArgs e)
        {
            foreach (HotkeyDef d in _defs)
                NativeMethods.UnregisterHotKey(this.Handle, d.Id);
            base.OnHandleDestroyed(e);
        }

        /// <summary>覆盖注册热键；vk==0 表示仅移除。返回 RegisterHotKey 结果（false=被占用）。</summary>
        public bool ApplyHotkey(int id, uint mods, uint vk)
        {
            HotkeyDef existing = _defs.Find(d => d.Id == id);
            if (existing != null)
            {
                if (IsHandleCreated)
                    NativeMethods.UnregisterHotKey(this.Handle, id);
                _defs.Remove(existing);
            }
            if (vk == 0)
                return true;
            if (IsHandleCreated)
            {
                if (!NativeMethods.RegisterHotKey(this.Handle, id, mods | NativeMethods.MOD_NOREPEAT, vk))
                    return false;
            }
            _defs.Add(new HotkeyDef { Id = id, Mods = mods, Vk = vk });
            return true;
        }

        public void UnapplyHotkey(int id)
        {
            HotkeyDef existing = _defs.Find(d => d.Id == id);
            if (existing != null)
            {
                if (IsHandleCreated)
                    NativeMethods.UnregisterHotKey(this.Handle, id);
                _defs.Remove(existing);
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == NativeMethods.WM_HOTKEY)
            {
                int id = m.WParam.ToInt32();
                EventHandler<HotkeyEventArgs> handler = HotkeyPressed;
                if (handler != null)
                    handler(this, new HotkeyEventArgs(id));
                return;
            }
            base.WndProc(ref m);
        }
    }

    /// <summary>
    /// 截屏 + 保存 + 剪切板 的高层封装。集中承载 CopyFromScreen / Clipboard / 窗口句柄等
    /// 操作，PowerShell 侧只调用这些高层方法，不直接接触 Win32 细节。
    /// </summary>
    public static class CaptureService
    {
        /// <summary>当前前台窗口句柄。</summary>
        public static IntPtr GetFrontWindow()
        {
            return NativeMethods.GetForegroundWindow();
        }

        /// <summary>窗口是否已最小化。</summary>
        public static bool IsMinimized(IntPtr h)
        {
            return NativeMethods.IsIconic(h);
        }

        /// <summary>窗口可见矩形（优先 DWM 扩展帧边界，去阴影；失败回退）。裁剪到虚拟屏幕范围。</summary>
        public static void GetWindowBounds(IntPtr h, out int x, out int y, out int w, out int hh)
        {
            RECT r = new RECT();
            int hr = NativeMethods.DwmGetWindowAttribute(h, NativeMethods.DWMWA_EXTENDED_FRAME_BOUNDS, out r, Marshal.SizeOf(typeof(RECT)));
            if (hr != 0)
                NativeMethods.GetWindowRect(h, out r);
            Rectangle vs = SystemInformation.VirtualScreen;
            int x1 = Math.Max(r.Left, vs.X);
            int y1 = Math.Max(r.Top, vs.Y);
            int x2 = Math.Min(r.Right, vs.X + vs.Width);
            int y2 = Math.Min(r.Bottom, vs.Y + vs.Height);
            x = x1; y = y1; w = x2 - x1; hh = y2 - y1;
        }

        /// <summary>Win 键（左/右）当前是否按下。</summary>
        public static bool IsWinKeyDown()
        {
            return (NativeMethods.GetKeyState(91) & 0x8000) != 0
                || (NativeMethods.GetKeyState(92) & 0x8000) != 0;
        }

        public static void DestroyIconHandle(IntPtr h)
        {
            NativeMethods.DestroyIcon(h);
        }

        /// <summary>
        /// 截取 (x,y,w,h) 区域 → 写剪切板 →（可选）按「前缀_番号.扩展名」保存。
        /// saveToFile=false 时只写剪切板，filePath 返回 null。
        /// filePath 返回实际保存的文件路径；clipboardOk 表示剪切板是否写入成功。
        /// </summary>
        public static void Capture(
            int x, int y, int w, int h,
            string saveDir, string prefix, string format, int jpgQuality, int padWidth,
            bool saveToFile,
            out string filePath, out bool clipboardOk)
        {
            filePath = null;
            clipboardOk = false;
            if (w <= 0 || h <= 0)
                throw new ArgumentException("Capture width and height must be positive.");

            using (Bitmap bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.CopyFromScreen(x, y, 0, 0, new Size(w, h));
                }
                clipboardOk = TrySetClipboard(bmp);
                if (saveToFile)
                {
                    if (string.IsNullOrWhiteSpace(saveDir))
                        throw new ArgumentException("saveDir cannot be empty when saveToFile is true.");
                    if (!System.IO.Directory.Exists(saveDir))
                        System.IO.Directory.CreateDirectory(saveDir);
                    filePath = NextFileName(saveDir, prefix, format, padWidth);
                    SaveBitmap(bmp, filePath, format, jpgQuality);
                }
            }
        }

        private static bool TrySetClipboard(Image img)
        {
            for (int i = 0; i < 5; i++)
            {
                try
                {
                    Clipboard.SetImage(img);
                    return true;
                }
                catch
                {
                    System.Threading.Thread.Sleep(100);
                }
            }
            return false;
        }

        private static string NextFileName(string dir, string prefix, string format, int padWidth)
        {
            int safePad = Math.Max(1, Math.Min(9, padWidth));
            string pattern = "^" + System.Text.RegularExpressions.Regex.Escape(prefix) + "_(\\d+)\\.(png|jpg|jpeg)$";
            System.Text.RegularExpressions.Regex re =
                new System.Text.RegularExpressions.Regex(pattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            int max = 0;
            foreach (string f in System.IO.Directory.GetFiles(dir))
            {
                System.Text.RegularExpressions.Match m = re.Match(System.IO.Path.GetFileName(f));
                if (m.Success)
                {
                    int n;
                    if (int.TryParse(m.Groups[1].Value, out n) && n > max)
                        max = n;
                }
            }
            int num = max + 1;
            string path;
            do
            {
                string name = prefix + "_" + num.ToString("D" + safePad.ToString()) + "." + format;
                path = System.IO.Path.Combine(dir, name);
                num++;
            } while (System.IO.File.Exists(path));
            return path;
        }

        private static void SaveBitmap(Bitmap bmp, string path, string format, int jpgQuality)
        {
            if (string.Equals(format, "jpg", StringComparison.OrdinalIgnoreCase))
            {
                int safeQuality = Math.Max(10, Math.Min(100, jpgQuality));
                System.Drawing.Imaging.ImageCodecInfo enc = null;
                foreach (System.Drawing.Imaging.ImageCodecInfo c in System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders())
                {
                    if (c.MimeType == "image/jpeg") { enc = c; break; }
                }
                if (enc == null)
                {
                    bmp.Save(path, System.Drawing.Imaging.ImageFormat.Jpeg);
                    return;
                }
                using (System.Drawing.Imaging.EncoderParameters p = new System.Drawing.Imaging.EncoderParameters(1))
                {
                    using (System.Drawing.Imaging.EncoderParameter ep = new System.Drawing.Imaging.EncoderParameter(
                        System.Drawing.Imaging.Encoder.Quality, (long)safeQuality))
                    {
                        p.Param[0] = ep;
                        bmp.Save(path, enc, p);
                    }
                }
            }
            else
            {
                bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
            }
        }
    }
}
