using System;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace NeisAnalyzer
{
    /// <summary>
    /// 화면이 깜빡이거나 버벅이지 않게 하는 도우미.
    /// 1) 창 안의 칸(패널·표·목록)을 모두 '다 그린 다음 한 번에 보여 주기(더블 버퍼)'로 바꾼다. 나중에 생기는 칸도 저절로.
    ///    글 입력칸·고르기 상자는 윈도우가 직접 그리므로 건드리지 않는다.
    /// 2) 창 크기를 끌어서 바꾸는 동안에만 창 전체를 한 번에 그린다(WS_EX_COMPOSITED). 다 바꾸면 원래대로 돌려서
    ///    글 입력칸의 깜빡이는 막대(커서)가 사라지는 문제가 생기지 않게 한다.
    /// 3) Freeze: 화면을 크게 바꾸는 동안 그리기를 멈췄다가 끝나면 한 번에 보여 준다.
    /// </summary>
    internal static class Smooth
    {
        private const int GWL_EXSTYLE = -20, WS_EX_COMPOSITED = 0x02000000, WM_SETREDRAW = 0x000B;
        [DllImport("user32.dll", EntryPoint = "GetWindowLong")] private static extern int GetWindowLong(IntPtr h, int i);
        [DllImport("user32.dll", EntryPoint = "SetWindowLong")] private static extern int SetWindowLong(IntPtr h, int i, int v);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);

        private static readonly PropertyInfo Buffered =
            typeof(Control).GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic);
        private static readonly ConditionalWeakTable<Control, object> Done = new ConditionalWeakTable<Control, object>();

        public static void Apply(Control root)
        {
            if (root == null) return;
            object seen;
            if (Done.TryGetValue(root, out seen)) return;
            Done.Add(root, null);
            if (!(root is TextBoxBase || root is ComboBox || root is UpDownBase || root is WebBrowser))
            {
                try { Buffered.SetValue(root, true, null); } catch { }
            }
            var form = root as Form;
            if (form != null)
            {
                form.ResizeBegin += (s, e) => SetComposited(form, true);
                form.ResizeEnd += (s, e) => SetComposited(form, false);
            }
            root.ControlAdded += (s, e) => Apply(e.Control);
            foreach (Control c in root.Controls) Apply(c);
        }

        private static void SetComposited(Form f, bool on)
        {
            if (!f.IsHandleCreated) return;
            int ex = GetWindowLong(f.Handle, GWL_EXSTYLE);
            SetWindowLong(f.Handle, GWL_EXSTYLE, on ? ex | WS_EX_COMPOSITED : ex & ~WS_EX_COMPOSITED);
            if (!on) f.Invalidate(true);
        }

        /// <summary>action을 하는 동안 control을 다시 그리지 않다가, 끝나면 한 번에 그린다.</summary>
        public static void Freeze(Control c, Action action)
        {
            if (c == null || !c.IsHandleCreated) { action(); return; }
            SendMessage(c.Handle, WM_SETREDRAW, IntPtr.Zero, IntPtr.Zero);
            try { action(); }
            finally
            {
                SendMessage(c.Handle, WM_SETREDRAW, (IntPtr)1, IntPtr.Zero);
                c.Invalidate(true);
            }
        }
    }
}
