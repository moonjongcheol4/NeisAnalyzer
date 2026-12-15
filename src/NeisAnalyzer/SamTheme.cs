using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace NeisAnalyzer
{
    /// <summary>
    /// 한결에서 고른 글꼴과 아이콘을 따라간다.
    /// 켤 때 %LOCALAPPDATA%\SamDoguham\theme.json을 한 번 읽는다. 한결을 안 쓰거나 파일에 문제가 있으면
    /// 아무것도 하지 않아서, 프로그램은 원래 글꼴(맑은 고딕)과 원래 아이콘으로 나온다.
    /// 읽기만 하고, 파일을 만들거나 고치지 않는다.
    /// </summary>
    public static class SamTheme
    {
        private class Face { public PrivateFontCollection Holder; public FontFamily Family; public FontStyle Style; }

        private static readonly string Root = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SamDoguham");
        private static readonly Face Regular, Bold;
        private static readonly string IconFolder;

        /// <summary>한결 글꼴을 쓰고 있는지</summary>
        public static bool On { get { return Regular != null; } }

        static SamTheme()
        {
            try
            {
                var path = Path.Combine(Root, "theme.json");
                if (!File.Exists(path)) return;
                var data = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(path, Encoding.UTF8));
                if (data == null) return;
                IconFolder = Inside(Get(data, "iconFolder"));
                Regular = Load(Inside(Get(data, "fontFile")), FontStyle.Regular);
                if (Regular != null) Bold = Load(Inside(Get(data, "fontFileBold")), FontStyle.Bold);
            }
            catch (Exception) { }
        }

        private static string Get(Dictionary<string, object> data, string key)
        {
            object v;
            return data.TryGetValue(key, out v) ? v as string : null;
        }

        /// <summary>한결 폴더 안의 경로만 믿는다. 아니면 null.</summary>
        private static string Inside(string path)
        {
            if (string.IsNullOrEmpty(path)) return null;
            var full = Path.GetFullPath(path);
            return full.StartsWith(Root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) ? full : null;
        }

        /// <summary>글꼴 파일을 올리고 정말 쓸 수 있는지 해 본다. 안 되면 null.</summary>
        private static Face Load(string file, FontStyle want)
        {
            if (file == null || !File.Exists(file)) return null;
            try
            {
                var fonts = new PrivateFontCollection();   // 놓아 버리면 글꼴도 사라지므로 Face가 계속 들고 있는다
                fonts.AddFontFile(file);
                foreach (var family in fonts.Families)
                    foreach (var style in new[] { want, FontStyle.Regular, FontStyle.Bold })
                    {
                        if (!family.IsStyleAvailable(style)) continue;
                        using (new Font(family, 10f, style, GraphicsUnit.Point)) { }
                        return new Face { Holder = fonts, Family = family, Style = style };
                    }
            }
            catch (Exception) { }
            return null;
        }

        /// <summary>한결 글꼴. 쓸 수 없으면 null (부르는 쪽에서 원래 글꼴을 쓴다).</summary>
        public static Font Make(float size, bool bold)
        {
            var face = (bold ? Bold : null) ?? Regular;
            if (face == null) return null;
            try { return new Font(face.Family, size, face.Style, GraphicsUnit.Point); }
            catch (Exception) { return null; }
        }

        /// <summary>한결에서 고른 세트의 아이콘. 없으면 null.</summary>
        public static Icon LoadIcon(string toolId)
        {
            try
            {
                if (IconFolder == null) return null;
                var file = Path.Combine(IconFolder, toolId + ".ico");
                return File.Exists(file) ? new Icon(file) : null;
            }
            catch (Exception) { return null; }
        }

        /// <summary>파일에서 올린 글꼴은 윈도우 기본 글자 그리기로는 안 보인다. 그림 그리기 방식으로 매끈하게 그린다.</summary>
        public static void Smooth(Graphics g)
        {
            if (On) g.TextRenderingHint = TextRenderingHint.AntiAlias;
        }
    }

    // 글자를 보여 주는 칸은 Label·Button 대신 아래 것을 쓴다. 한결 글꼴이 없으면 원래 칸과 똑같다.

    public class SmoothLabel : Label
    {
        public SmoothLabel() { UseCompatibleTextRendering = SamTheme.On; }
        protected override void OnPaint(PaintEventArgs e) { SamTheme.Smooth(e.Graphics); base.OnPaint(e); }
    }

    public class SmoothButton : Button
    {
        public SmoothButton() { UseCompatibleTextRendering = SamTheme.On; }
        protected override void OnPaint(PaintEventArgs e) { SamTheme.Smooth(e.Graphics); base.OnPaint(e); }
    }
}
