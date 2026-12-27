using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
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

    [StructLayout(LayoutKind.Sequential)]
    public struct POINT
    {
        public int X;
        public int Y;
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

    [StructLayout(LayoutKind.Sequential)]
    public struct INPUT
    {
        public uint type;
        public INPUTUNION u;
    }

    [StructLayout(LayoutKind.Explicit)]
    public struct INPUTUNION
    {
        [FieldOffset(0)] public MOUSEINPUT mi;
        [FieldOffset(0)] public KEYBDINPUT ki;
        [FieldOffset(0)] public HARDWAREINPUT hi;
    }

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

    [StructLayout(LayoutKind.Sequential)]
    public struct HARDWAREINPUT
    {
        public uint uMsg;
        public ushort wParamL;
        public ushort wParamH;
    }

    public delegate IntPtr LowLevelMouseProc(int nCode, IntPtr wParam, IntPtr lParam);

    public static class NativeMethods
    {
        public const int WM_HOTKEY = 0x0312;
        public const int WM_APP_MOUSE_HOTKEY = 0x8001;
        public const int WH_MOUSE_LL = 14;
        public const int WM_XBUTTONDOWN = 0x020B;
        public const int WM_XBUTTONUP = 0x020C;
        public const int DWMWA_EXTENDED_FRAME_BOUNDS = 9;

        public const uint MOD_ALT = 0x1;
        public const uint MOD_CONTROL = 0x2;
        public const uint MOD_SHIFT = 0x4;
        public const uint MOD_WIN = 0x8;
        public const uint MOD_NOREPEAT = 0x4000;

        public const uint VK_XBUTTON1 = 0x05;
        public const uint VK_XBUTTON2 = 0x06;

        public const uint INPUT_KEYBOARD = 1;
        public const uint KEYEVENTF_EXTENDEDKEY = 0x0001;
        public const uint KEYEVENTF_KEYUP = 0x0002;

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
        public static extern short GetAsyncKeyState(int vKey);

        [DllImport("user32.dll")]
        public static extern bool DestroyIcon(IntPtr hIcon);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, LowLevelMouseProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool PostMessage(IntPtr hWnd, int Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(uint nInputs, INPUT[] pInputs, int cbSize);
    }

    public class HotkeyEventArgs : EventArgs
    {
        public int Id { get; private set; }
        public HotkeyEventArgs(int id) { Id = id; }
    }

    /// <summary>
    /// 隐藏消息窗：接收键盘 WM_HOTKEY 与鼠标侧键 WH_MOUSE_LL，统一抛 HotkeyPressed 事件。
    /// 永不显示、永不抢焦点。
    /// </summary>
    public class HotkeyForm : Form
    {
        private class HotkeyDef
        {
            public int Id;
            public uint Mods;
            public uint Vk;
            public bool IsMouse;
        }

        private List<HotkeyDef> _defs = new List<HotkeyDef>();
        private IntPtr _mouseHook = IntPtr.Zero;
        private LowLevelMouseProc _mouseProc;
        private int _swallowUpMask = 0;
        public bool SuspendMouseHook = false;

        public event EventHandler<HotkeyEventArgs> HotkeyPressed;

        public HotkeyForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Location = new Point(-32000, -32000);
            Size = new Size(0, 0);
            _mouseProc = new LowLevelMouseProc(MouseHookCallback);
        }

        public static bool IsMouseVk(uint vk)
        {
            return vk == NativeMethods.VK_XBUTTON1 || vk == NativeMethods.VK_XBUTTON2;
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
            {
                if (!d.IsMouse)
                    NativeMethods.RegisterHotKey(this.Handle, d.Id, d.Mods | NativeMethods.MOD_NOREPEAT, d.Vk);
            }
            UpdateMouseHookState();
        }

        protected override void OnHandleDestroyed(EventArgs e)
        {
            UnhookMouse();
            foreach (HotkeyDef d in _defs)
            {
                if (!d.IsMouse)
                    NativeMethods.UnregisterHotKey(this.Handle, d.Id);
            }
            base.OnHandleDestroyed(e);
        }

        private bool HasMouseHotkeys()
        {
            for (int i = 0; i < _defs.Count; i++)
            {
                if (_defs[i].IsMouse) return true;
            }
            return false;
        }

        private bool EnsureMouseHook()
        {
            if (_mouseHook != IntPtr.Zero) return true;
            IntPtr hMod = NativeMethods.GetModuleHandle(null);
            _mouseHook = NativeMethods.SetWindowsHookEx(NativeMethods.WH_MOUSE_LL, _mouseProc, hMod, 0);
            return _mouseHook != IntPtr.Zero;
        }

        private void UnhookMouse()
        {
            if (_mouseHook != IntPtr.Zero)
            {
                NativeMethods.UnhookWindowsHookEx(_mouseHook);
                _mouseHook = IntPtr.Zero;
            }
            _swallowUpMask = 0;
        }

        private void UpdateMouseHookState()
        {
            if (IsHandleCreated && HasMouseHotkeys())
                EnsureMouseHook();
            else
                UnhookMouse();
        }

        private static uint GetCurrentModifiers()
        {
            uint mods = 0;
            if ((NativeMethods.GetAsyncKeyState(0x11) & 0x8000) != 0) mods |= NativeMethods.MOD_CONTROL;
            if ((NativeMethods.GetAsyncKeyState(0x12) & 0x8000) != 0) mods |= NativeMethods.MOD_ALT;
            if ((NativeMethods.GetAsyncKeyState(0x10) & 0x8000) != 0) mods |= NativeMethods.MOD_SHIFT;
            if ((NativeMethods.GetAsyncKeyState(0x5B) & 0x8000) != 0 || (NativeMethods.GetAsyncKeyState(0x5C) & 0x8000) != 0)
                mods |= NativeMethods.MOD_WIN;
            return mods;
        }

        private IntPtr MouseHookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0 && !SuspendMouseHook)
            {
                int msg = wParam.ToInt32();
                if (msg == NativeMethods.WM_XBUTTONDOWN || msg == NativeMethods.WM_XBUTTONUP)
                {
                    MSLLHOOKSTRUCT info = (MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(MSLLHOOKSTRUCT));
                    int xbtn = (int)((info.mouseData >> 16) & 0xFFFF);
                    uint vk = 0;
                    if (xbtn == 1) vk = NativeMethods.VK_XBUTTON1;
                    else if (xbtn == 2) vk = NativeMethods.VK_XBUTTON2;

                    if (vk != 0)
                    {
                        if (msg == NativeMethods.WM_XBUTTONDOWN)
                        {
                            uint mods = GetCurrentModifiers();
                            for (int i = 0; i < _defs.Count; i++)
                            {
                                HotkeyDef d = _defs[i];
                                if (d.IsMouse && d.Vk == vk && d.Mods == mods)
                                {
                                    _swallowUpMask |= xbtn;
                                    if (IsHandleCreated)
                                        NativeMethods.PostMessage(this.Handle, NativeMethods.WM_APP_MOUSE_HOTKEY, (IntPtr)d.Id, IntPtr.Zero);
                                    return (IntPtr)1;
                                }
                            }
                        }
                        else if (msg == NativeMethods.WM_XBUTTONUP)
                        {
                            if ((_swallowUpMask & xbtn) != 0)
                            {
                                _swallowUpMask &= ~xbtn;
                                return (IntPtr)1;
                            }
                        }
                    }
                }
            }
            return NativeMethods.CallNextHookEx(_mouseHook, nCode, wParam, lParam);
        }

        /// <summary>覆盖注册热键（支持键盘与鼠标侧键 XButton1/XButton2）；vk==0 表示仅移除。</summary>
        public bool ApplyHotkey(int id, uint mods, uint vk)
        {
            UnapplyHotkey(id);
            if (vk == 0)
                return true;

            bool isMouse = IsMouseVk(vk);
            if (isMouse)
            {
                // 检查同组合鼠标热键冲突
                for (int i = 0; i < _defs.Count; i++)
                {
                    if (_defs[i].IsMouse && _defs[i].Vk == vk && _defs[i].Mods == mods)
                        return false;
                }
                _defs.Add(new HotkeyDef { Id = id, Mods = mods, Vk = vk, IsMouse = true });
                if (IsHandleCreated && !EnsureMouseHook())
                {
                    _defs.RemoveAll(d => d.Id == id);
                    return false;
                }
                return true;
            }
            else
            {
                if (IsHandleCreated)
                {
                    if (!NativeMethods.RegisterHotKey(this.Handle, id, mods | NativeMethods.MOD_NOREPEAT, vk))
                        return false;
                }
                _defs.Add(new HotkeyDef { Id = id, Mods = mods, Vk = vk, IsMouse = false });
                return true;
            }
        }

        public void UnapplyHotkey(int id)
        {
            HotkeyDef existing = _defs.Find(d => d.Id == id);
            if (existing != null)
            {
                if (!existing.IsMouse && IsHandleCreated)
                    NativeMethods.UnregisterHotKey(this.Handle, id);
                _defs.Remove(existing);
                if (existing.IsMouse)
                    UpdateMouseHookState();
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == NativeMethods.WM_HOTKEY || m.Msg == NativeMethods.WM_APP_MOUSE_HOTKEY)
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
    /// 截屏 + 保存 + 剪切板 的高层封装。
    /// </summary>
    public static class CaptureService
    {
        public static IntPtr GetFrontWindow()
        {
            return NativeMethods.GetForegroundWindow();
        }

        public static bool IsMinimized(IntPtr h)
        {
            return NativeMethods.IsIconic(h);
        }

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

        public static bool IsWinKeyDown()
        {
            return (NativeMethods.GetKeyState(91) & 0x8000) != 0
                || (NativeMethods.GetKeyState(92) & 0x8000) != 0;
        }

        public static void DestroyIconHandle(IntPtr h)
        {
            NativeMethods.DestroyIcon(h);
        }

        public static void Capture(
            int x, int y, int w, int h,
            string saveDir, string prefix, string format, int jpgQuality, int padWidth,
            bool saveToFile,
            out string filePath, out bool clipboardOk)
        {
            int cw, ch;
            CaptureEx(x, y, w, h, saveDir, prefix, format, jpgQuality, padWidth, saveToFile, true, null, out filePath, out clipboardOk, out cw, out ch);
        }

        /// <summary>
        /// 扩展截屏方法：支持控制是否写入剪贴板、以及同时输出一份原始 PNG 到批量记录临时文件。
        /// </summary>
        public static void CaptureEx(
            int x, int y, int w, int h,
            string saveDir, string prefix, string format, int jpgQuality, int padWidth,
            bool saveToFile, bool writeClipboard, string batchPngPath,
            out string filePath, out bool clipboardOk, out int capWidth, out int capHeight)
        {
            filePath = null;
            clipboardOk = false;
            capWidth = w;
            capHeight = h;
            if (w <= 0 || h <= 0)
                throw new ArgumentException("Capture width and height must be positive.");

            using (Bitmap bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.CopyFromScreen(x, y, 0, 0, new Size(w, h));
                }
                if (writeClipboard)
                {
                    clipboardOk = TrySetClipboard(bmp);
                }
                if (!string.IsNullOrEmpty(batchPngPath))
                {
                    string bdir = Path.GetDirectoryName(batchPngPath);
                    if (!string.IsNullOrEmpty(bdir) && !Directory.Exists(bdir))
                        Directory.CreateDirectory(bdir);
                    bmp.Save(batchPngPath, System.Drawing.Imaging.ImageFormat.Png);
                }
                if (saveToFile)
                {
                    if (string.IsNullOrWhiteSpace(saveDir))
                        throw new ArgumentException("saveDir cannot be empty when saveToFile is true.");
                    if (!Directory.Exists(saveDir))
                        Directory.CreateDirectory(saveDir);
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
                    Thread.Sleep(100);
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
            foreach (string f in Directory.GetFiles(dir))
            {
                System.Text.RegularExpressions.Match m = re.Match(Path.GetFileName(f));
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
                path = Path.Combine(dir, name);
                num++;
            } while (File.Exists(path));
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

    /// <summary>
    /// 键盘输入注入与文本粘贴封装（SendInput + 修饰键松开等待）。
    /// </summary>
    public static class InputService
    {
        private static bool AnyModifierDown()
        {
            return (NativeMethods.GetAsyncKeyState(0x11) & 0x8000) != 0  // Ctrl
                || (NativeMethods.GetAsyncKeyState(0x12) & 0x8000) != 0  // Alt
                || (NativeMethods.GetAsyncKeyState(0x10) & 0x8000) != 0  // Shift
                || (NativeMethods.GetAsyncKeyState(0x5B) & 0x8000) != 0  // LWin
                || (NativeMethods.GetAsyncKeyState(0x5C) & 0x8000) != 0; // RWin
        }

        public static void WaitModifiersReleased(int timeoutMs)
        {
            int waited = 0;
            while (waited < timeoutMs && AnyModifierDown())
            {
                Thread.Sleep(15);
                waited += 15;
            }
        }

        private static bool IsExtendedKey(ushort vk)
        {
            // 方向键（Left/Up/Right/Down）及导航键需带 KEYEVENTF_EXTENDEDKEY
            return vk == 0x25 || vk == 0x26 || vk == 0x27 || vk == 0x28
                || vk == 0x21 || vk == 0x22 || vk == 0x23 || vk == 0x24
                || vk == 0x2D || vk == 0x2E;
        }

        private static INPUT MakeKeyInput(ushort vk, bool keyUp)
        {
            uint flags = 0;
            if (IsExtendedKey(vk)) flags |= NativeMethods.KEYEVENTF_EXTENDEDKEY;
            if (keyUp) flags |= NativeMethods.KEYEVENTF_KEYUP;
            INPUT inp = new INPUT();
            inp.type = NativeMethods.INPUT_KEYBOARD;
            inp.u.ki = new KEYBDINPUT
            {
                wVk = vk,
                wScan = 0,
                dwFlags = flags,
                time = 0,
                dwExtraInfo = IntPtr.Zero
            };
            return inp;
        }

        public static void SendKey(ushort vk)
        {
            INPUT[] inputs = new INPUT[2];
            inputs[0] = MakeKeyInput(vk, false);
            inputs[1] = MakeKeyInput(vk, true);
            NativeMethods.SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(INPUT)));
        }

        public static void SendKeyWithWait(ushort vk)
        {
            WaitModifiersReleased(800);
            SendKey(vk);
        }

        public static void SendCtrlV()
        {
            INPUT[] inputs = new INPUT[4];
            inputs[0] = MakeKeyInput(0x11, false); // Ctrl down
            inputs[1] = MakeKeyInput(0x56, false); // V down
            inputs[2] = MakeKeyInput(0x56, true);  // V up
            inputs[3] = MakeKeyInput(0x11, true);  // Ctrl up
            NativeMethods.SendInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(INPUT)));
        }

        public static void SendPaste()
        {
            WaitModifiersReleased(800);
            SendCtrlV();
        }

        public static bool TrySetClipboardText(string text)
        {
            if (text == null) text = "";
            for (int i = 0; i < 5; i++)
            {
                try
                {
                    Clipboard.SetText(text, TextDataFormat.UnicodeText);
                    return true;
                }
                catch
                {
                    Thread.Sleep(80);
                }
            }
            return false;
        }

        public static bool PasteText(string text)
        {
            WaitModifiersReleased(800);
            if (!TrySetClipboardText(text))
                return false;
            Thread.Sleep(40);
            SendCtrlV();
            return true;
        }
    }

    /// <summary>
    /// 构造 Windows 剪贴板 HTML Format (CF_HTML) 复合表格数据，供 Excel 一次 Ctrl+V 粘贴多图。
    /// </summary>
    public static class BatchService
    {
        public static int CalcRowSpan(int imageHeightPx, double rowHeightPt)
        {
            double safePt = rowHeightPt < 1.0 ? 1.0 : rowHeightPt;
            double rowHeightPx = safePt * 96.0 / 72.0;
            int rows = (int)Math.Ceiling(imageHeightPx / rowHeightPx);
            return rows < 1 ? 1 : rows;
        }

        public static byte[] BuildCfHtmlBytes(string[] imagePaths, int[] imageWidths, int[] imageHeights, double rowHeightPt, int gapRows)
        {
            if (imagePaths == null || imagePaths.Length == 0)
                throw new ArgumentException("imagePaths cannot be empty.");

            double safePt = rowHeightPt < 1.0 ? 1.0 : rowHeightPt;
            int safeGap = gapRows < 0 ? 0 : gapRows;
            string ptStr = safePt.ToString("0.##", CultureInfo.InvariantCulture);
            int rowPxInt = Math.Max(1, (int)Math.Round(safePt * 96.0 / 72.0));
            string emptyRow = "<tr style=\"height:" + ptStr + "pt;mso-height-source:userset;\" height=\"" + rowPxInt.ToString(CultureInfo.InvariantCulture) + "\"><td></td></tr>\r\n";

            StringBuilder frag = new StringBuilder();
            frag.Append("<table>\r\n");
            for (int i = 0; i < imagePaths.Length; i++)
            {
                int w = imageWidths[i];
                int h = imageHeights[i];
                int span = CalcRowSpan(h, safePt);
                string uri = new Uri(Path.GetFullPath(imagePaths[i])).AbsoluteUri;
                string safeUri = uri.Replace("&", "&amp;").Replace("\"", "&quot;");

                frag.Append("<tr style=\"height:").Append(ptStr)
                    .Append("pt;mso-height-source:userset;\" height=\"").Append(rowPxInt.ToString(CultureInfo.InvariantCulture))
                    .Append("\"><td><img src=\"").Append(safeUri)
                    .Append("\" width=\"").Append(w.ToString(CultureInfo.InvariantCulture))
                    .Append("\" height=\"").Append(h.ToString(CultureInfo.InvariantCulture))
                    .Append("\" /></td></tr>\r\n");

                for (int r = 1; r < span; r++)
                    frag.Append(emptyRow);

                if (i < imagePaths.Length - 1)
                {
                    for (int g = 0; g < safeGap; g++)
                        frag.Append(emptyRow);
                }
            }
            frag.Append("</table>");

            string htmlPrefix =
                "<html xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\" xmlns=\"http://www.w3.org/TR/REC-html40\">\r\n" +
                "<head><meta charset=\"utf-8\"><style>table{border-collapse:collapse;}td{padding:0;vertical-align:top;}</style></head>\r\n" +
                "<body>\r\n<!--StartFragment-->";
            string htmlSuffix = "<!--EndFragment-->\r\n</body>\r\n</html>";

            const string headerTemplate =
                "Version:0.9\r\n" +
                "StartHTML:0000000000\r\n" +
                "EndHTML:0000000000\r\n" +
                "StartFragment:0000000000\r\n" +
                "EndFragment:0000000000\r\n";

            UTF8Encoding utf8 = new UTF8Encoding(false);
            int headerBytes = utf8.GetByteCount(headerTemplate);
            int prefixBytes = utf8.GetByteCount(htmlPrefix);
            int fragBytes = utf8.GetByteCount(frag.ToString());
            int suffixBytes = utf8.GetByteCount(htmlSuffix);

            int startHtml = headerBytes;
            int startFragment = headerBytes + prefixBytes;
            int endFragment = startFragment + fragBytes;
            int endHtml = endFragment + suffixBytes;

            string header =
                "Version:0.9\r\n" +
                "StartHTML:" + startHtml.ToString("D10", CultureInfo.InvariantCulture) + "\r\n" +
                "EndHTML:" + endHtml.ToString("D10", CultureInfo.InvariantCulture) + "\r\n" +
                "StartFragment:" + startFragment.ToString("D10", CultureInfo.InvariantCulture) + "\r\n" +
                "EndFragment:" + endFragment.ToString("D10", CultureInfo.InvariantCulture) + "\r\n";

            return utf8.GetBytes(header + htmlPrefix + frag.ToString() + htmlSuffix);
        }

        public static byte[] BuildCfHtmlFromFiles(string[] imagePaths, double rowHeightPt, int gapRows)
        {
            if (imagePaths == null || imagePaths.Length == 0)
                throw new ArgumentException("imagePaths cannot be empty.");
            int[] widths = new int[imagePaths.Length];
            int[] heights = new int[imagePaths.Length];
            for (int i = 0; i < imagePaths.Length; i++)
            {
                using (Image img = Image.FromFile(imagePaths[i]))
                {
                    widths[i] = img.Width;
                    heights[i] = img.Height;
                }
            }
            return BuildCfHtmlBytes(imagePaths, widths, heights, rowHeightPt, gapRows);
        }

        public static string BuildCfHtmlString(string[] imagePaths, int[] imageWidths, int[] imageHeights, double rowHeightPt, int gapRows)
        {
            byte[] bytes = BuildCfHtmlBytes(imagePaths, imageWidths, imageHeights, rowHeightPt, gapRows);
            return new UTF8Encoding(false).GetString(bytes);
        }

        public static bool TrySetClipboardHtml(byte[] cfHtmlUtf8Bytes)
        {
            for (int i = 0; i < 5; i++)
            {
                try
                {
                    DataObject data = new DataObject();
                    data.SetData(DataFormats.Html, new MemoryStream(cfHtmlUtf8Bytes));
                    Clipboard.SetDataObject(data, true);
                    return true;
                }
                catch
                {
                    Thread.Sleep(100);
                }
            }
            return false;
        }
    }

    /// <summary>
    /// 角落状态悬浮条（置顶、永不抢焦点、鼠标穿透）。
    /// </summary>
    public class HudForm : Form
    {
        private Label _lblMain;
        private Label _lblSub;
        private Panel _accentBar;
        private string _position = "BottomRight";

        public HudForm()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.FromArgb(28, 30, 36);
            Opacity = 0.88;
            Font = new Font("Microsoft YaHei UI", 9);

            _accentBar = new Panel();
            _accentBar.Dock = DockStyle.Left;
            _accentBar.Width = 5;
            _accentBar.BackColor = Color.FromArgb(52, 120, 216);

            _lblMain = new Label();
            _lblMain.AutoSize = true;
            _lblMain.ForeColor = Color.White;
            _lblMain.Location = new Point(12, 6);
            _lblMain.Font = new Font("Microsoft YaHei UI", 9, FontStyle.Bold);

            _lblSub = new Label();
            _lblSub.AutoSize = true;
            _lblSub.ForeColor = Color.FromArgb(195, 200, 210);
            _lblSub.Location = new Point(12, 26);
            _lblSub.Font = new Font("Microsoft YaHei UI", 8.5f);

            Controls.Add(_lblMain);
            Controls.Add(_lblSub);
            Controls.Add(_accentBar);
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                // WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT (鼠标穿透)
                cp.ExStyle |= 0x08000000 | 0x00000080 | 0x00000020;
                return cp;
            }
        }

        public void SetCornerPosition(string pos)
        {
            if (!string.IsNullOrEmpty(pos))
                _position = pos;
            Reposition();
        }

        public void UpdateStatus(string mainText, string subText, bool isRecording, bool isAutoRunning)
        {
            _lblMain.Text = mainText ?? "";
            _lblSub.Text = subText ?? "";

            if (isAutoRunning)
                _accentBar.BackColor = Color.FromArgb(46, 170, 96);   // 绿：自动执行中
            else if (isRecording)
                _accentBar.BackColor = Color.FromArgb(220, 68, 55);   // 红：多图记录中
            else
                _accentBar.BackColor = Color.FromArgb(52, 120, 216);  // 蓝：就绪

            int padX = 12;
            int padY = 6;
            _lblMain.Location = new Point(padX, padY);
            int mainH = _lblMain.PreferredHeight;
            _lblSub.Location = new Point(padX, padY + mainH + 3);
            int maxW = Math.Max(_lblMain.PreferredWidth, _lblSub.PreferredWidth);
            int w = Math.Max(190, Math.Min(560, maxW + padX + 14));
            int h = string.IsNullOrEmpty(_lblSub.Text)
                ? (padY + mainH + padY)
                : (padY + mainH + 3 + _lblSub.PreferredHeight + padY);
            Size = new Size(w, h);
            Reposition();
        }

        private void Reposition()
        {
            Rectangle wa = Screen.PrimaryScreen.WorkingArea;
            int margin = 14;
            int x = wa.Right - Width - margin;
            int y = wa.Bottom - Height - margin;
            if (string.Equals(_position, "TopRight", StringComparison.OrdinalIgnoreCase))
            {
                x = wa.Right - Width - margin;
                y = wa.Top + margin;
            }
            else if (string.Equals(_position, "TopLeft", StringComparison.OrdinalIgnoreCase))
            {
                x = wa.Left + margin;
                y = wa.Top + margin;
            }
            else if (string.Equals(_position, "BottomLeft", StringComparison.OrdinalIgnoreCase))
            {
                x = wa.Left + margin;
                y = wa.Bottom - Height - margin;
            }
            Location = new Point(x, y);
        }
    }
}
