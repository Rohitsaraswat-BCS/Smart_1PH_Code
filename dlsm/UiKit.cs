using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace dlsm
{
    // Theme colors (same palette as HHU_FILE page)
    public static class UiTheme
    {
        public static readonly Color FormBack = Color.FromArgb(243, 244, 246);
        public static readonly Color CardBack = Color.White;
        public static readonly Color CardBorder = Color.FromArgb(229, 231, 235);
        public static readonly Color TextMain = Color.FromArgb(31, 41, 55);
        public static readonly Color TextMuted = Color.FromArgb(75, 85, 99);

        public static readonly Color Primary = Color.FromArgb(0, 82, 204);
        public static readonly Color PrimaryHover = Color.FromArgb(7, 71, 166);
        public static readonly Color PrimaryDown = Color.FromArgb(0, 62, 153);

        public static readonly Color Line = Color.FromArgb(209, 213, 219);
        public static readonly Color LineHover = Color.FromArgb(156, 163, 175);
        public static readonly Color HoverBack = Color.FromArgb(243, 244, 246);
        public static readonly Color DownBack = Color.FromArgb(229, 231, 235);

        public static readonly Color DangerText = Color.FromArgb(185, 28, 28);
        public static readonly Color DangerLine = Color.FromArgb(252, 165, 165);
        public static readonly Color DangerHover = Color.FromArgb(254, 242, 242);
        public static readonly Color DangerDown = Color.FromArgb(254, 226, 226);

        public static readonly Color DisabledBack = Color.FromArgb(243, 244, 246);
        public static readonly Color DisabledLine = Color.FromArgb(229, 231, 235);
        public static readonly Color DisabledText = Color.FromArgb(156, 163, 175);
        public static readonly Color Placeholder = Color.FromArgb(107, 114, 128);

        public static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            GraphicsPath p = new GraphicsPath();
            if (radius <= 0.5f)
            {
                p.AddRectangle(r);
                return p;
            }
            float d = radius * 2f;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }

    internal static class NativeTheme
    {
        [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hWnd, string pszSubAppName, string pszSubIdList);

        public static void Dark(Control c)
        {
            try { SetWindowTheme(c.Handle, "DarkMode_Explorer", null); }
            catch (Exception) { }
        }
    }

    // Combo ki asli height yahan save hoti hai, taaki TextBox frames ki height bilkul same rahe
    public static class UiMetrics
    {
        public static int FieldHeight;
    }

    // GroupBox jo card ki tarah dikhta hai (rounded corners, white fill, light border).
    // Iske andar ke TextBox/RichTextBox (BorderStyle = None) ke peeche rounded "field frame"
    // bhi ye khud draw karta hai, isliye TextBox ka type aur events same rehte hain.
    public class RoundedGroupBox : GroupBox
    {
        private const int FieldPadX = 8;
        private const int FieldPadY = 3;
        private const int MultiPad = 10;

        private int _radius = 8;
        private bool _showBorder = true;
        private Font _titleFont;

        public RoundedGroupBox()
        {
            SetStyle(ControlStyles.UserPaint |
                     ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            BackColor = UiTheme.CardBack;
        }

        [Category("Appearance"), DefaultValue(8)]
        public int Radius
        {
            get { return _radius; }
            set { _radius = value; Invalidate(); }
        }

        [Category("Appearance"), DefaultValue(true)]
        public bool ShowBorder
        {
            get { return _showBorder; }
            set { _showBorder = value; Invalidate(); }
        }

        private void DisposeTitleFont()
        {
            if (_titleFont != null)
            {
                _titleFont.Dispose();
                _titleFont = null;
            }
        }

        protected override void OnFontChanged(EventArgs e)
        {
            DisposeTitleFont();
            base.OnFontChanged(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) DisposeTitleFont();
            base.Dispose(disposing);
        }

        // ---- field frame support ----

        protected override void OnControlAdded(ControlEventArgs e)
        {
            base.OnControlAdded(e);
            TextBoxBase tb = e.Control as TextBoxBase;
            if (tb != null)
            {
                tb.EnabledChanged += FieldStateChanged;
                tb.VisibleChanged += FieldStateChanged;
                tb.BackColorChanged += FieldStateChanged;
                tb.Enter += FieldStateChanged;
                tb.Leave += FieldStateChanged;
                tb.Move += FieldStateChanged;
                tb.Resize += FieldStateChanged;
                tb.HandleCreated += ConsoleHandleCreated;
                SyncFieldBack(tb);
                if (tb.IsHandleCreated) ConsoleHandleCreated(tb, EventArgs.Empty);
            }
        }

        // Dark console ke scrollbars bhi dark (Windows 10+), baaki jagah kuch nahi hota
        private static void ConsoleHandleCreated(object sender, EventArgs e)
        {
            TextBoxBase tb = sender as TextBoxBase;
            if (tb != null && tb.Multiline && tb.BackColor.GetBrightness() < 0.4f)
                NativeTheme.Dark(tb);
        }

        protected override void OnControlRemoved(ControlEventArgs e)
        {
            TextBoxBase tb = e.Control as TextBoxBase;
            if (tb != null)
            {
                tb.EnabledChanged -= FieldStateChanged;
                tb.VisibleChanged -= FieldStateChanged;
                tb.BackColorChanged -= FieldStateChanged;
                tb.Enter -= FieldStateChanged;
                tb.Leave -= FieldStateChanged;
                tb.Move -= FieldStateChanged;
                tb.Resize -= FieldStateChanged;
                tb.HandleCreated -= ConsoleHandleCreated;
            }
            base.OnControlRemoved(e);
        }

        private void FieldStateChanged(object sender, EventArgs e)
        {
            TextBoxBase tb = sender as TextBoxBase;
            if (tb != null) SyncFieldBack(tb);
            Invalidate();
        }

        // Normal (white) field ka BackColor enabled/disabled ke hisaab se badalta hai.
        // Dark console jaise custom BackColor ko touch nahi karta.
        private static void SyncFieldBack(TextBoxBase tb)
        {
            if (tb.BorderStyle != BorderStyle.None) return;
            int c = tb.BackColor.ToArgb();
            if (c != Color.White.ToArgb() && c != UiTheme.DisabledBack.ToArgb()) return;
            Color want = tb.Enabled ? Color.White : UiTheme.DisabledBack;
            if (c != want.ToArgb()) tb.BackColor = want;
        }

        private void DrawFieldFrames(Graphics g, float s)
        {
            foreach (Control c in Controls)
            {
                TextBoxBase tb = c as TextBoxBase;
                if (tb == null || !tb.Visible || tb.BorderStyle != BorderStyle.None) continue;

                bool multi = tb.Multiline;
                int px = (int)Math.Round((multi ? MultiPad : FieldPadX) * s);
                Rectangle r;
                if (multi)
                {
                    r = tb.Bounds;
                    r.Inflate(px, px);
                }
                else
                {
                    int h = UiMetrics.FieldHeight > 0
                        ? UiMetrics.FieldHeight
                        : tb.Height + 2 * (int)Math.Round(FieldPadY * s);
                    int cy = tb.Top + tb.Height / 2;
                    r = new Rectangle(tb.Left - px, cy - h / 2, tb.Width + 2 * px, h);
                }

                bool light = tb.BackColor.GetBrightness() > 0.6f;
                Color line = tb.BackColor;
                if (light)
                    line = !tb.Enabled ? UiTheme.DisabledLine : (tb.Focused ? UiTheme.Primary : UiTheme.Line);

                RectangleF rf = new RectangleF(r.X + 0.5f, r.Y + 0.5f, r.Width - 1.5f, r.Height - 1.5f);
                using (GraphicsPath path = UiTheme.RoundRect(rf, 5 * s))
                using (SolidBrush fill = new SolidBrush(tb.BackColor))
                using (Pen pen = new Pen(line))
                {
                    g.FillPath(fill, path);
                    g.DrawPath(pen, path);
                }
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (Width < 2 || Height < 2) return;

            Graphics g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : SystemColors.Control);
            g.SmoothingMode = SmoothingMode.AntiAlias;

            float s = g.DpiX / 120f;
            RectangleF rect = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);

            using (GraphicsPath path = UiTheme.RoundRect(rect, Radius * s))
            using (SolidBrush fill = new SolidBrush(BackColor))
            {
                g.FillPath(fill, path);
                if (_showBorder)
                {
                    using (Pen pen = new Pen(UiTheme.CardBorder))
                        g.DrawPath(pen, path);
                }
            }

            DrawFieldFrames(g, s);

            if (!string.IsNullOrEmpty(Text))
            {
                if (_titleFont == null)
                    _titleFont = new Font("Segoe UI Semibold", Font.SizeInPoints, FontStyle.Regular, GraphicsUnit.Point);

                TextRenderer.DrawText(g, Text, _titleFont,
                    new Point((int)(14 * s), (int)(8 * s)), ForeColor,
                    TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            }
        }
    }

    public enum UiButtonStyle
    {
        Secondary,
        Primary,
        Danger
    }

    // Button jo rounded corners aur flat modern style me dikhta hai
    public class RoundedButton : Button
    {
        private bool _hover;
        private bool _down;
        private int _radius = 5;
        private UiButtonStyle _style = UiButtonStyle.Secondary;

        public RoundedButton()
        {
            SetStyle(ControlStyles.UserPaint |
                     ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw |
                     ControlStyles.SupportsTransparentBackColor, true);
            Cursor = Cursors.Hand;
        }

        [Category("Appearance"), DefaultValue(5)]
        public int Radius
        {
            get { return _radius; }
            set { _radius = value; Invalidate(); }
        }

        [Category("Appearance"), DefaultValue(UiButtonStyle.Secondary)]
        public UiButtonStyle ButtonStyle
        {
            get { return _style; }
            set { _style = value; Invalidate(); }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            _down = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs mevent)
        {
            if (mevent.Button == MouseButtons.Left)
            {
                _down = true;
                Invalidate();
            }
            base.OnMouseDown(mevent);
        }

        protected override void OnMouseUp(MouseEventArgs mevent)
        {
            _down = false;
            Invalidate();
            base.OnMouseUp(mevent);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            _hover = false;
            _down = false;
            Cursor = Enabled ? Cursors.Hand : Cursors.Default;
            base.OnEnabledChanged(e);
            Invalidate();
        }

        private void GetColors(out Color back, out Color line, out Color fore)
        {
            if (!Enabled)
            {
                back = UiTheme.DisabledBack;
                line = UiTheme.DisabledLine;
                fore = UiTheme.DisabledText;
                return;
            }

            switch (_style)
            {
                case UiButtonStyle.Primary:
                    back = _down ? UiTheme.PrimaryDown : (_hover ? UiTheme.PrimaryHover : UiTheme.Primary);
                    line = back;
                    fore = Color.White;
                    break;

                case UiButtonStyle.Danger:
                    back = _down ? UiTheme.DangerDown : (_hover ? UiTheme.DangerHover : Color.White);
                    line = UiTheme.DangerLine;
                    fore = UiTheme.DangerText;
                    break;

                default:
                    back = _down ? UiTheme.DownBack : (_hover ? UiTheme.HoverBack : Color.White);
                    line = _hover ? UiTheme.LineHover : UiTheme.Line;
                    fore = UiTheme.TextMain;
                    break;
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (Width < 2 || Height < 2) return;

            Graphics g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : SystemColors.Control);
            g.SmoothingMode = SmoothingMode.AntiAlias;

            float s = g.DpiX / 120f;
            Color back, line, fore;
            GetColors(out back, out line, out fore);

            bool focusRing = Focused && ShowFocusCues && Enabled;
            if (focusRing && _style != UiButtonStyle.Primary)
                line = UiTheme.Primary;

            RectangleF rect = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
            using (GraphicsPath path = UiTheme.RoundRect(rect, Radius * s))
            using (SolidBrush fill = new SolidBrush(back))
            using (Pen pen = new Pen(line))
            {
                g.FillPath(fill, path);
                g.DrawPath(pen, path);
            }

            if (focusRing && _style == UiButtonStyle.Primary)
            {
                RectangleF inner = new RectangleF(2.5f, 2.5f, Width - 5.5f, Height - 5.5f);
                using (GraphicsPath ip = UiTheme.RoundRect(inner, Math.Max(0, Radius * s - 2)))
                using (Pen wp = new Pen(Color.White))
                    g.DrawPath(wp, ip);
            }

            TextFormatFlags flags = TextFormatFlags.HorizontalCenter |
                                    TextFormatFlags.VerticalCenter |
                                    TextFormatFlags.SingleLine |
                                    TextFormatFlags.EndEllipsis |
                                    TextFormatFlags.NoPadding;
            if (!ShowKeyboardCues) flags |= TextFormatFlags.HidePrefix;

            TextRenderer.DrawText(g, Text, Font, ClientRectangle, fore, flags);
        }
    }

    // ComboBox jiska type/events/Text sab same hai, sirf border rounded aur arrow flat draw hota hai.
    // (Native ComboBox ke upar overlay paint hota hai, isliye DropDown/editable behaviour nahi badalta.)
    public class RoundedComboBox : ComboBox
    {
        private const int WM_PAINT = 0x000F;

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left, Top, Right, Bottom;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct COMBOBOXINFO
        {
            public int cbSize;
            public RECT rcItem;
            public RECT rcButton;
            public int stateButton;
            public IntPtr hwndCombo;
            public IntPtr hwndItem;
            public IntPtr hwndList;
        }

        [DllImport("user32.dll")]
        private static extern bool GetComboBoxInfo(IntPtr hwndCombo, ref COMBOBOXINFO pcbi);

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        private const int EM_SETMARGINS = 0x00D3;
        private const int EC_LEFTMARGIN = 0x0001;

        private int _radius = 5;
        private string _hint = "";

        public RoundedComboBox()
        {
            BackColor = Color.White;
        }

        [Category("Appearance"), DefaultValue(5)]
        public int Radius
        {
            get { return _radius; }
            set { _radius = value; Invalidate(); }
        }

        // Jab tak Text == HintText hai, text grey (placeholder jaisa) dikhta hai
        [Category("Appearance"), DefaultValue("")]
        public string HintText
        {
            get { return _hint; }
            set { _hint = value ?? ""; UpdateHintColor(); }
        }

        private void UpdateHintColor()
        {
            if (_hint.Length == 0) return;
            Color want = (Text == _hint) ? UiTheme.Placeholder : UiTheme.TextMain;
            if (ForeColor.ToArgb() != want.ToArgb()) ForeColor = want;
        }

        protected override void OnTextChanged(EventArgs e)
        {
            base.OnTextChanged(e);
            UpdateHintColor();
        }

        // Editable combo ke andar ka text bhi TextBox jaisa 8px andar se shuru ho
        private void ApplyTextInset()
        {
            if (!IsHandleCreated || DropDownStyle == ComboBoxStyle.DropDownList) return;
            try
            {
                COMBOBOXINFO info = new COMBOBOXINFO();
                info.cbSize = Marshal.SizeOf(typeof(COMBOBOXINFO));
                if (!GetComboBoxInfo(Handle, ref info) || info.hwndItem == IntPtr.Zero) return;
                float s;
                using (Graphics g = CreateGraphics()) s = g.DpiX / 120f;
                int margin = Math.Max(0, (int)Math.Round(8 * s) - info.rcItem.Left);
                SendMessage(info.hwndItem, EM_SETMARGINS, (IntPtr)EC_LEFTMARGIN, (IntPtr)margin);
            }
            catch (Exception)
            {
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            ApplyTextInset();
        }

        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            if (Height > 0) UiMetrics.FieldHeight = Height;
            ApplyTextInset();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            ApplyTextInset();
        }

        protected override void OnEnter(EventArgs e)
        {
            base.OnEnter(e);
            Invalidate();
        }

        protected override void OnLeave(EventArgs e)
        {
            base.OnLeave(e);
            Invalidate();
        }

        protected override void OnDropDown(EventArgs e)
        {
            base.OnDropDown(e);
            Invalidate();
        }

        protected override void OnDropDownClosed(EventArgs e)
        {
            base.OnDropDownClosed(e);
            Invalidate();
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == WM_PAINT && IsHandleCreated && Width > 8 && Height > 8)
                DrawOverlay();
        }

        private void DrawOverlay()
        {
            try
            {
                using (Graphics g = Graphics.FromHwnd(Handle))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    float s = g.DpiX / 120f;

                    Color parentBack = Parent != null ? Parent.BackColor : SystemColors.Control;
                    Color fillColor = Enabled ? BackColor : UiTheme.DisabledBack;
                    Color line = !Enabled ? UiTheme.DisabledLine : ((ContainsFocus || DroppedDown) ? UiTheme.Primary : UiTheme.Line);

                    COMBOBOXINFO info = new COMBOBOXINFO();
                    info.cbSize = Marshal.SizeOf(typeof(COMBOBOXINFO));
                    Rectangle btn;
                    if (GetComboBoxInfo(Handle, ref info))
                        btn = Rectangle.FromLTRB(info.rcButton.Left, 1, Width - 1, Height - 1);
                    else
                        btn = new Rectangle(Width - (int)(22 * s), 1, (int)(22 * s) - 1, Height - 2);

                    RectangleF rf = new RectangleF(0.5f, 0.5f, Width - 1.5f, Height - 1.5f);
                    using (GraphicsPath path = UiTheme.RoundRect(rf, Radius * s))
                    {
                        // 1) native arrow button ko flat white se cover karo
                        using (SolidBrush fill = new SolidBrush(fillColor))
                            g.FillRectangle(fill, btn);

                        // 2) chevron arrow
                        float cx = btn.Left + btn.Width / 2f;
                        float cy = btn.Top + btn.Height / 2f;
                        float hw = 4f * s;
                        float hh = 2.2f * s;
                        using (Pen ap = new Pen(Enabled ? UiTheme.TextMuted : UiTheme.DisabledText, 1.6f))
                        {
                            ap.StartCap = LineCap.Round;
                            ap.EndCap = LineCap.Round;
                            ap.LineJoin = LineJoin.Round;
                            g.DrawLines(ap, new PointF[] {
                                new PointF(cx - hw, cy - hh),
                                new PointF(cx, cy + hh),
                                new PointF(cx + hw, cy - hh) });
                        }

                        // 3) corners ke bahar ka hissa parent color se mask karo
                        using (Region outside = new Region(new Rectangle(0, 0, Width, Height)))
                        {
                            outside.Exclude(path);
                            using (SolidBrush pb = new SolidBrush(parentBack))
                                g.FillRegion(pb, outside);
                        }

                        // 4) rounded border
                        using (Pen pen = new Pen(line))
                            g.DrawPath(pen, path);
                    }
                }
            }
            catch (Exception)
            {
                // overlay fail ho to native look hi rehne do
            }
        }
    }

    // ProgressBar ka type same (ProgressBar), sirf look patli rounded blue bar ka
    public class RoundedProgressBar : ProgressBar
    {
        private const int PBM_SETPOS = 0x0402;
        private const int PBM_DELTAPOS = 0x0403;
        private const int PBM_STEPIT = 0x0405;

        public RoundedProgressBar()
        {
            SetStyle(ControlStyles.UserPaint |
                     ControlStyles.AllPaintingInWmPaint |
                     ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw, true);
        }

        // Value badalte hi (chahe kisi bhi jagah se) ye event aata hai
        public event EventHandler ProgressChanged;

        // ExternalMode = true: bar backend ke Value (fake 10-10 steps) se nahi, Percent se chalta hai
        private bool _externalMode;
        private int _percent;

        [System.ComponentModel.Category("Behavior"), System.ComponentModel.DefaultValue(false)]
        public bool ExternalMode
        {
            get { return _externalMode; }
            set { _externalMode = value; Invalidate(); }
        }

        [System.ComponentModel.Category("Behavior"), System.ComponentModel.DefaultValue(0)]
        public int Percent
        {
            get { return _percent; }
            set
            {
                int v = value < 0 ? 0 : (value > 100 ? 100 : value);
                if (v == _percent) return;
                _percent = v;
                Invalidate();
                Update();   // UI thread busy ho tab bhi bar turant move kare
            }
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == PBM_SETPOS || m.Msg == PBM_DELTAPOS || m.Msg == PBM_STEPIT)
            {
                Invalidate();
                Update();   // UI thread busy ho (Thread.Sleep) tab bhi bar turant move kare

                EventHandler h = ProgressChanged;
                if (h != null) h(this, EventArgs.Empty);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            if (Width < 2 || Height < 2) return;

            Graphics g = e.Graphics;
            g.Clear(Parent != null ? Parent.BackColor : SystemColors.Control);
            g.SmoothingMode = SmoothingMode.AntiAlias;

            RectangleF rect = new RectangleF(0, 0, Width, Height);
            float radius = Height / 2f;

            using (GraphicsPath track = UiTheme.RoundRect(rect, radius))
            {
                using (SolidBrush tb = new SolidBrush(UiTheme.DownBack))
                    g.FillPath(tb, track);

                int range = Maximum - Minimum;
                float frac = 0f;
                if (_externalMode) frac = _percent / 100f;
                else if (range > 0 && Value > Minimum) frac = (Value - Minimum) / (float)range;

                if (frac > 0f)
                {
                    float w = rect.Width * frac;
                    if (w < Height) w = Height;
                    g.SetClip(track);
                    using (SolidBrush fb = new SolidBrush(UiTheme.Primary))
                        g.FillRectangle(fb, 0, 0, w, Height);
                    g.ResetClip();
                }
            }
        }
    }
}
