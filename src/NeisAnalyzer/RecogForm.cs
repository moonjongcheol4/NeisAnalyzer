using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace NeisAnalyzer
{
    /// <summary>인정점 창: 왼쪽에서 결시생을 고르고, 오른쪽에서 사유 → 계산 방법 → 숫자를 확인한다.</summary>
    public class RecogForm : Form
    {
        static readonly Color Deep = Color.FromArgb(27, 92, 56), Soft = Color.FromArgb(230, 242, 234), Accent = Color.FromArgb(33, 115, 70), Back = Color.FromArgb(243, 244, 241), Dim = Color.FromArgb(90, 90, 90);
        readonly RecogData _d; readonly float _scale; readonly string _folder;
        readonly Font _base, _bold, _title, _input, _inputBold;
        int S(int px) => (int)Math.Round(px * _scale);
        bool _loading;
        public bool Changed, Saved;

        DataGridView _list;
        Label _who, _hint, _formula, _result, _caution, _means, _todo, _neisResult;
        ComboBox _reason, _method;
        TextBox _rate, _neis, _memo;
        TableLayoutPanel _methodRow;
        Control[] _step4 = new Control[0];   // 사유를 고른 뒤에 보여 주는 ④번 줄들
        Label _rateLabel, _ratePct, _step2, _step3;
        readonly Label[] _inLabel = new Label[4]; readonly TextBox[] _in = new TextBox[4]; readonly Label[] _inSrc = new Label[4];
        Button _auto, _remove, _evidence;
        CheckBox _docs, _mask, _roundMeans;
        Panel _detail; TableLayoutPanel _form;
        ToolTip _tip = new ToolTip();

        RecogEntry Cur => _list.CurrentRow == null ? null : _list.CurrentRow.Tag as RecogEntry;

        public RecogForm(RecogData d, float scale, Font baseFont, Font bold, Font title, Font input, Font inputBold, Icon icon, string folder)
        {
            _d = d; _scale = scale; _base = baseFont; _bold = bold; _title = title; _input = input; _inputBold = inputBold; _folder = folder;
            Text = "인정점 부여"; AutoScaleMode = AutoScaleMode.None; Font = input; BackColor = Back;
            if (icon != null) Icon = icon;
            StartPosition = FormStartPosition.CenterParent; MinimizeBox = false; ShowInTaskbar = false;
            var wa = Screen.PrimaryScreen.WorkingArea;
            MinimumSize = new Size(Math.Min(S(960), wa.Width), Math.Min(S(600), wa.Height));
            Size = new Size(Math.Min(S(1240), wa.Width), Math.Min(S(900), wa.Height));
            Build();
            FillList(null);
            Shown += (s, e) => { WrapLabels(); FitHeight(); };
            if (_d.Dropped.Count > 0) Shown += (s, e) => MessageBox.Show(this, "전에 입력한 내용 중 지금 파일과 맞지 않아 쓰지 않은 것이 있습니다.\n\n" + string.Join("\n", _d.Dropped.Take(10)), "인정점", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        Label L(string t, Font f = null, Color? c = null) => new SmoothLabel { Text = t, Font = f ?? _base, ForeColor = c ?? Color.FromArgb(40, 40, 40), AutoSize = true, Margin = new Padding(0, S(4), 0, S(2)) };
        Button B(string t, int w, bool primary)
        {
            var b = new SmoothButton { Text = t, Width = S(w), Height = S(40), FlatStyle = FlatStyle.Flat, Font = _bold, Margin = new Padding(0, 0, S(8), S(6)), Cursor = Cursors.Hand };
            if (primary) { b.BackColor = Accent; b.ForeColor = Color.White; b.FlatAppearance.BorderSize = 0; } else { b.BackColor = Color.White; b.ForeColor = Deep; b.FlatAppearance.BorderColor = Accent; }
            b.FlatAppearance.MouseOverBackColor = primary ? Color.FromArgb(27, 99, 60) : Soft;   // 누르는 순간 반응
            b.FlatAppearance.MouseDownBackColor = primary ? Color.FromArgb(20, 78, 46) : Color.FromArgb(205, 230, 214);
            b.EnabledChanged += (s, e) => { if (primary) b.BackColor = b.Enabled ? Accent : Color.FromArgb(180, 180, 180); else { b.ForeColor = b.Enabled ? Deep : Color.Gray; b.FlatAppearance.BorderColor = b.Enabled ? Accent : Color.LightGray; } };
            return b;
        }

        void Build()
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 3, Padding = new Padding(S(16), S(12), S(16), S(10)) };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50)); root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize)); root.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(root);
            Smooth.Apply(this);   // 깜빡임·버벅임 줄이기

            var head = new TableLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, ColumnCount = 1, Margin = new Padding(0, 0, 0, S(8)) };
            head.Controls.Add(L("인정점 부여", _title, Deep));
            head.Controls.Add(L("필요할 때만 쓰는 기능입니다. 결시생은 저절로 찾았습니다. 학생을 고르고 사유를 정하면 인정점이 계산되고, 숫자는 모두 고칠 수 있습니다.", null, Dim));
            head.Controls.Add(L("비율의 처음 값은 서울시교육청 2026 중학교 지침입니다. 계산식은 학교 학업성적관리규정과 맞는지 꼭 확인하세요.", null, Dim));
            root.Controls.Add(head, 0, 0); head.Margin = new Padding(0, 0, S(12), S(8));

            // --- 왼쪽: 결시생 목록 ---
            var left = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Margin = new Padding(0, 0, S(12), 0) };
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize)); left.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); left.RowStyles.Add(new RowStyle(SizeType.AutoSize)); left.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _todo = L("", _bold, Deep); left.Controls.Add(_todo, 0, 0);
            _list = new DataGridView
            {
                Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false, AllowUserToResizeRows = false, RowHeadersVisible = false, MultiSelect = false, SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BackgroundColor = Color.White, BorderStyle = BorderStyle.FixedSingle, Font = _input, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill, EnableHeadersVisualStyles = false, ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing, ColumnHeadersHeight = S(32), Margin = new Padding(0, S(4), 0, S(8))
            };
            _list.ColumnHeadersDefaultCellStyle.BackColor = Deep; _list.ColumnHeadersDefaultCellStyle.ForeColor = Color.White; _list.ColumnHeadersDefaultCellStyle.Font = _inputBold;
            _list.DefaultCellStyle.SelectionBackColor = Color.FromArgb(198, 226, 208); _list.DefaultCellStyle.SelectionForeColor = Color.Black;
            _list.DefaultCellStyle.Font = _input;
            _list.RowTemplate.Height = S(32);
            foreach (var c in new[] { ("학생", 30), ("결시한 평가", 34), ("인정점", 17), ("상태", 25) }) { int i = _list.Columns.Add(c.Item1, c.Item1); _list.Columns[i].FillWeight = c.Item2; _list.Columns[i].SortMode = DataGridViewColumnSortMode.NotSortable; }
            _list.SelectionChanged += (s, e) => { if (!_loading) ShowDetail(); };
            left.Controls.Add(_list, 0, 1);
            var lb = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0) };
            var add = B("학생 추가", 130, false); add.Click += (s, e) => AddStudent();
            _remove = B("추가한 줄 빼기", 150, false); _remove.Click += (s, e) => { var c = Cur; if (c == null || !c.Added) return; _d.Entries.Remove(c); Touch(); _d.Recalc(); FillList(null); };
            lb.Controls.Add(add); lb.Controls.Add(_remove); left.Controls.Add(lb, 0, 2);
            _means = L("", null, Dim); _means.Dock = DockStyle.Fill; left.Controls.Add(_means, 0, 3);
            _roundMeans = new CheckBox { Text = "평균을 소수 둘째 자리로 반올림해서 계산 (지침 예시 방식)", Font = _input, AutoSize = true, Checked = _d.RoundMeans, Margin = new Padding(0, S(4), 0, 0) };
            _roundMeans.CheckedChanged += (s, e) => { if (_loading) return; _d.SetRoundMeans(_roundMeans.Checked); Touch(); _d.Recalc(); RefreshCur(true); };
            left.RowStyles.Add(new RowStyle(SizeType.AutoSize)); left.Controls.Add(_roundMeans, 0, 4);
            root.Controls.Add(left, 0, 1);

            // --- 오른쪽: 한 명 자세히 ---
            _detail = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = Color.White, BorderStyle = BorderStyle.FixedSingle, Padding = new Padding(S(16), S(10), S(16), S(10)) };
            root.Controls.Add(_detail, 1, 0); root.SetRowSpan(_detail, 2);
            _form = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, ColumnCount = 1 };
            _form.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            int line = 0;
            void AddRow(Control c) { _form.RowStyles.Add(new RowStyle(SizeType.AutoSize)); _form.Controls.Add(c, 0, line++); _form.RowCount = line; }   // 줄 번호를 정해 두어야 숨겼다 보일 때 순서가 바뀌지 않는다
            // 제목과 입력 칸을 한 줄에 놓아 세로 자리를 아낀다
            TableLayoutPanel Pair(Control a, Control b)
            {
                var t = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top, ColumnCount = 2, RowCount = 1, Margin = new Padding(0, S(2), 0, S(2)) };
                t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                a.Margin = new Padding(0, S(5), S(10), 0); t.Controls.Add(a, 0, 0); t.Controls.Add(b, 1, 0);
                return t;
            }
            _detail.Controls.Add(_form);
            _who = L("", _bold, Deep); AddRow(_who);

            _reason = Combo(); _reason.SelectedIndexChanged += (s, e) => { if (_loading || Cur == null || !(_reason.SelectedItem is RecogReason)) return; _d.ApplyReason(Cur, ((RecogReason)_reason.SelectedItem).Code); Touch(); RefreshCur(true); };
            AddRow(Pair(L("① 결시 사유", _bold), _reason));
            _hint = L("", null, Dim); AddRow(_hint);

            _step2 = L("② 계산 방법", _bold);
            _method = Combo(); _method.SelectedIndexChanged += (s, e) => { if (_loading || Cur == null || _method.SelectedIndex < 0) return; _d.ChangeMethod(Cur, Recog.MethodsFor(Cur.IsPerf)[_method.SelectedIndex]); Touch(); RefreshCur(true); };
            _methodRow = Pair(_step2, _method); AddRow(_methodRow);

            _step3 = L("③ 숫자 확인", _bold); AddRow(_step3);
            var g = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top, ColumnCount = 3, Margin = new Padding(0) };
            g.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); g.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); g.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int i = 0; i < 4; i++)
            {
                int k = i;
                _inLabel[i] = L(""); _in[i] = Box(96); _inSrc[i] = L("", null, Dim);
                _in[i].TextChanged += (s, e) => { if (_loading || Cur == null) return; double? v; bool ok = Parse(_in[k].Text, out v); _in[k].BackColor = ok ? Color.White : Color.MistyRose; Cur.Edited[k] = true; Cur.Inputs[k] = ok ? v : null; Touch(); _d.Recalc(); RefreshCur(false); };
                g.Controls.Add(_inLabel[i], 0, i); g.Controls.Add(_in[i], 1, i); g.Controls.Add(_inSrc[i], 2, i);
            }
            _rateLabel = L("인정 비율"); _rate = Box(96); _ratePct = L("%", null, Dim);
            _rate.TextChanged += (s, e) => { if (_loading || Cur == null) return; double? v; bool ok = Parse(_rate.Text, out v); _rate.BackColor = ok ? Color.White : Color.MistyRose; Cur.Rate = ok ? v : null; Touch(); _d.Recalc(); RefreshCur(false); };
            g.Controls.Add(_rateLabel, 0, 4); g.Controls.Add(_rate, 1, 4); g.Controls.Add(_ratePct, 2, 4);
            AddRow(g);
            _auto = B("파일에서 읽은 값으로 되돌리기", 260, false); _auto.Margin = new Padding(0, S(6), 0, S(4));
            _auto.Click += (s, e) => { if (Cur == null) return; Cur.Edited = new bool[4]; Cur.Inputs = new double?[4]; if (Cur.ReasonInfo != null) Cur.Rate = Cur.ReasonInfo.Rate; Touch(); _d.Recalc(); RefreshCur(true); };
            AddRow(_auto);

            var box = new TableLayoutPanel { AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Dock = DockStyle.Top, ColumnCount = 1, BackColor = Soft, Padding = new Padding(S(12), S(6), S(12), S(8)), Margin = new Padding(0, S(6), 0, S(6)) };
            _result = L("", _title, Deep); _formula = L("");
            box.Controls.Add(_result, 0, 0); box.Controls.Add(_formula, 0, 1); AddRow(box);
            _caution = L("", null, Color.FromArgb(160, 82, 0)); AddRow(_caution);

            int step4 = line; AddRow(L("④ 마무리 확인", _bold));
            _docs = new CheckBox { Text = "증빙서류와 학교장 승인을 확인했습니다", Font = _input, AutoSize = true, Margin = new Padding(0, S(4), 0, S(4)) };
            _docs.CheckedChanged += (s, e) => { if (_loading || Cur == null) return; Cur.DocsOk = _docs.Checked; Touch(); RefreshCur(false); };
            AddRow(_docs);
            var nr = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0), WrapContents = false };
            nr.Controls.Add(L("나이스에 나온 인정점 (비교용, 없어도 됨)  ")); _neis = Box(90); nr.Controls.Add(_neis); _neisResult = L("", _bold); _neisResult.Margin = new Padding(S(8), S(4), 0, 0); nr.Controls.Add(_neisResult);
            _neis.TextChanged += (s, e) => { if (_loading || Cur == null) return; double? v; bool ok = Parse(_neis.Text, out v); _neis.BackColor = ok ? Color.White : Color.MistyRose; Cur.Neis = ok ? v : null; Touch(); RefreshCur(false); };
            AddRow(nr);
            _memo = new TextBox { Font = _input, Dock = DockStyle.Top, Margin = new Padding(0, S(2), 0, S(4)) };
            _memo.TextChanged += (s, e) => { if (_loading || Cur == null) return; Cur.Memo = _memo.Text; Touch(); };
            AddRow(Pair(L("메모 (근거표 비고)"), _memo));
            _tip.SetToolTip(_memo, "근거표의 비고 칸에 들어갑니다. 예: 위원회 심의 날짜");
            _step4 = _form.Controls.Cast<Control>().Where(c => _form.GetRow(c) >= step4).ToArray();
            _detail.Resize += (s, e) => WrapLabels(); left.Resize += (s, e) => { int lw = Math.Max(100, left.ClientSize.Width - S(8)); _means.MaximumSize = new Size(lw, 0); foreach (Control c in head.Controls) c.MaximumSize = new Size(lw, 0); };

            // --- 아래 단추 ---
            var foot = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = new Padding(0, S(10), 0, 0) };
            foot.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); foot.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var fl = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0) };
            var save = B("입력 저장", 130, false); save.Click += (s, e) => SaveInput();
            var load = B("불러오기", 120, false); load.Click += (s, e) => LoadInput();
            _evidence = B("심의용 근거표 만들기", 210, false); _evidence.Click += (s, e) => SaveEvidence();
            _mask = new CheckBox { Text = "근거표에서 이름 가리기(김○○)", Font = _input, AutoSize = true, Margin = new Padding(S(4), S(9), 0, 0) };
            fl.Controls.Add(save); fl.Controls.Add(load); fl.Controls.Add(_evidence); fl.Controls.Add(_mask);
            var ok2 = B("닫고 점수에 반영", 180, true); ok2.Margin = new Padding(0); ok2.Click += (s, e) => Close();
            foot.Controls.Add(fl, 0, 0); foot.Controls.Add(ok2, 1, 0);
            root.Controls.Add(foot, 0, 2); root.SetColumnSpan(foot, 2);
        }

        ComboBox Combo()
        {
            var c = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Font = _input, Dock = DockStyle.Top, Margin = new Padding(0, S(2), 0, S(2)), MaxDropDownItems = 14 };
            c.MouseWheel += (s, e) => { if (!c.DroppedDown) ((HandledMouseEventArgs)e).Handled = true; };   // 화면을 굴리다가 사유가 바뀌는 일을 막는다
            return c;
        }
        TextBox Box(int w) => new TextBox { Font = _input, Width = S(w), TextAlign = HorizontalAlignment.Right, Margin = new Padding(S(8), S(2), S(8), S(2)) };
        static bool Parse(string t, out double? v)
        {
            v = null; t = (t ?? "").Trim(); if (t.Length == 0) return true;
            var f = t.Split('/', '÷');   // "총점/인원"도 받는다 → 반올림하지 않은 평균
            if (f.Length == 2)
            {
                double p, q;
                if (!double.TryParse(f[0].Trim(), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out p) || !double.TryParse(f[1].Trim(), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out q) || q <= 0 || p / q > 100000) return false;
                v = (double)((decimal)p / (decimal)q); return true;
            }
            double d; if (!double.TryParse(t, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out d) || d > 100000) return false;
            v = d; return true;
        }
        void Touch() { Changed = true; Saved = false; }
        /// <summary>오른쪽 내용이 다 보이도록 창을 화면 안에서 필요한 만큼 키운다. 화면이 아주 작을 때만 스크롤이 남는다.</summary>
        void FitHeight()
        {
            if (!IsHandleCreated || WindowState != FormWindowState.Normal) return;
            int need = _form.PreferredSize.Height + _detail.Padding.Vertical + S(6) - _detail.ClientSize.Height;
            var wa = Screen.FromControl(this).WorkingArea;
            int to = Math.Min(wa.Height, Height + need);
            if (need <= 0 || to <= Height) return;
            SetBounds(Left, Math.Max(wa.Top, Math.Min(Top, wa.Bottom - to)), Width, to);
        }
        void WrapLabels()
        {
            int w = Math.Max(S(200), _detail.ClientSize.Width - _detail.Padding.Horizontal - S(24));
            foreach (var l in new[] { _who, _hint, _caution }) l.MaximumSize = new Size(w, 0);
            foreach (var l in new[] { _formula, _result }) l.MaximumSize = new Size(w - S(28), 0);
        }

        // ===================== 목록 =====================
        void FillList(RecogEntry select)
        {
            _loading = true;
            _list.Rows.Clear();
            foreach (var e in _d.Entries) { int i = _list.Rows.Add(); _list.Rows[i].Tag = e; FillRow(_list.Rows[i]); }
            if (_list.Rows.Count > 0)
            {
                var row = _list.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => r.Tag == select) ?? _list.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => !((RecogEntry)r.Tag).Value.HasValue && !((RecogEntry)r.Tag).Skipped) ?? _list.Rows[0];
                _list.CurrentCell = row.Cells[0];
            }
            _loading = false;
            ShowDetail();
        }
        void FillRow(DataGridViewRow r)
        {
            var e = (RecogEntry)r.Tag;
            r.Cells[0].Value = $"{e.HomeClassNo}-{e.Number} {e.Name}"; r.Cells[1].Value = e.Target;
            r.Cells[2].Value = e.Value.HasValue ? e.Value.Value.ToString("0.00") : "";
            string st = e.Skipped ? "대상 아님" : e.Reason == null ? "사유 선택" : e.Problem != null ? "입력 필요" : e.NeisResult.StartsWith("다름") ? "나이스와 다름" : !e.DocsOk ? "서류 확인 전" : "완료";
            r.Cells[3].Value = st;
            r.Cells[3].Style.ForeColor = st == "완료" ? Color.FromArgb(0, 112, 60) : st == "대상 아님" ? Dim : st == "서류 확인 전" ? Color.FromArgb(160, 82, 0) : Color.Firebrick;
            r.Cells[2].Style.Font = _inputBold;
        }
        void UpdateSummary()
        {
            int todo = _d.Entries.Count(e => !e.Skipped && !e.Value.HasValue), done = _d.Entries.Count(e => e.Value.HasValue);
            _todo.Text = _d.Entries.Count == 0 ? "찾은 결시생이 없습니다. 필요하면 [학생 추가]를 누르세요." : $"결시 {_d.Entries.Count}건 · 계산됨 {done}건" + (todo > 0 ? $" · 남은 것 {todo}건" : "");
            _means.Text = string.Join("\n", _d.ExamMeans.Values.Select(m => $"{m.Name} 과목평균 {Recog.Num(m.Value ?? 0)} = {Recog.Num(m.Sum)} ÷ {m.N} ({m.Source})")) + (_d.ExamMeans.Count > 0 ? "\n시험을 본 뒤 전출한 학생도 평균에 들어가야 합니다(지침). 빠졌으면 평균 칸에 총점/인원을 적으세요." : "");
            _evidence.Enabled = done > 0;
        }

        // ===================== 자세히 =====================
        void ShowDetail()
        {
            UpdateSummary();
            var e = Cur;
            _form.Visible = e != null; _remove.Enabled = e != null && e.Added;
            if (e == null) return;
            _loading = true;
            _who.Text = $"{e.HomeClassNo}반 {e.Number}번 {e.Name}  —  {e.Target}";
            _reason.Items.Clear(); _reason.Items.Add("(사유를 고르세요)"); foreach (var r in Recog.ReasonsFor(e.IsPerf)) _reason.Items.Add(r);
            _reason.SelectedItem = (object)e.ReasonInfo ?? _reason.Items[0];
            _method.Items.Clear(); foreach (var m in Recog.MethodsFor(e.IsPerf)) _method.Items.Add(Recog.MethodName(m));
            _docs.Checked = e.DocsOk; _neis.Text = e.Neis.HasValue ? Recog.Num(e.Neis.Value) : ""; _memo.Text = e.Memo ?? ""; _neis.BackColor = Color.White;
            _loading = false;
            RefreshCur(true);
            _detail.AutoScrollPosition = new Point(0, 0);
        }

        /// <param name="fillBoxes">숫자 칸도 다시 채울지. 글자를 치는 중에는 false여야 커서가 튀지 않는다.</param>
        void RefreshCur(bool fillBoxes)
        {
            var e = Cur; if (e == null) return;
            _loading = true;
            SuspendLayout();
            var r = e.ReasonInfo;
            bool on = r != null && !r.Skip;
            _hint.Text = r == null ? "사유에 따라 인정 비율이 정해집니다." : r.Hint ?? ""; _hint.Visible = _hint.Text.Length > 0;
            _methodRow.Visible = _step3.Visible = on;
            foreach (var c in _step4) c.Visible = r != null;
            _method.Enabled = on; _method.SelectedIndex = on ? Array.IndexOf(Recog.MethodsFor(e.IsPerf), e.Method) : -1;
            var labels = on ? Recog.InputLabels(e) : new string[0];
            for (int i = 0; i < 4; i++)
            {
                bool v = i < labels.Length; _inLabel[i].Visible = _in[i].Visible = _inSrc[i].Visible = v;
                if (!v) continue;
                _inLabel[i].Text = labels[i];
                if (fillBoxes) { _in[i].Text = e.Inputs[i].HasValue ? Recog.Num(e.Inputs[i].Value) : ""; _in[i].BackColor = Color.White; }
                _inSrc[i].Text = e.Edited[i] ? "직접 입력" : e.Inputs[i].HasValue ? "파일에서 읽음" : "입력하세요";
                _inSrc[i].ForeColor = !e.Inputs[i].HasValue ? Color.Firebrick : Dim;
            }
            bool rate = on && Recog.UsesRate(e.Method); _rateLabel.Visible = _rate.Visible = _ratePct.Visible = rate;
            if (fillBoxes) { _rate.Text = e.Rate.HasValue ? Recog.Num(e.Rate.Value) : ""; _rate.BackColor = Color.White; }
            _auto.Visible = on && (e.Edited.Any(x => x) || rate && e.Rate != r.Rate);
            _result.Text = !on ? (r == null ? "사유를 먼저 고르세요" : "인정점을 주지 않음") : e.Value.HasValue ? $"인정점 {e.Value.Value:0.00}점" : e.Problem;
            _result.Font = on && e.Value.HasValue ? _title : _bold; _result.ForeColor = on && !e.Value.HasValue ? Color.Firebrick : Deep;
            _formula.Text = on && e.Value.HasValue ? e.Formula : ""; _formula.Visible = _formula.Text.Length > 0;
            _caution.Text = string.Join("\n", e.Cautions.Select(c => "• " + c)); _caution.Visible = e.Cautions.Count > 0;
            _neisResult.Text = e.NeisResult == "일치" ? "일치 ✔" : e.NeisResult == "0.01 차이" ? "0.01 차이 (평균 반올림 칸을 바꿔 보세요)" : e.NeisResult;
            _neisResult.ForeColor = e.NeisResult == "일치" ? Color.FromArgb(0, 112, 60) : Color.Firebrick;
            WrapLabels();
            ResumeLayout(true);
            foreach (DataGridViewRow row in _list.Rows) FillRow(row);   // 평균이 바뀌면 다른 학생의 인정점도 바뀔 수 있다
            UpdateSummary();
            _loading = false;
            FitHeight();
        }

        // ===================== 단추 =====================
        void AddStudent()
        {
            using (var f = new Form { Text = "학생 추가", Font = _input, AutoScaleMode = AutoScaleMode.None, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, MinimizeBox = false, StartPosition = FormStartPosition.CenterParent, ClientSize = new Size(S(480), S(280)), BackColor = Back })
            {
                var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(S(16)) };
                var who = Combo(); foreach (var p in _d.People.Values.OrderBy(p => p.HomeClassNo).ThenBy(p => p.Number)) who.Items.Add(p);
                var what = Combo(); foreach (var e in _d.Exams) what.Items.Add(e); foreach (var a in _d.Settings.PerfAreas) what.Items.Add("수행 · " + a.Name);
                var ex = L("결시했는데 0점 등으로 점수가 적혀 있는 학생을 넣을 때 씁니다. 그 점수는 평균에서 빠지고 인정점으로 바뀝니다.", null, Dim); ex.MaximumSize = new Size(S(440), 0);
                var go = B("추가", 110, true); var no = B("취소", 110, false); no.DialogResult = DialogResult.Cancel; f.CancelButton = no; f.AcceptButton = go;
                var br = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, S(8), 0, 0) }; br.Controls.Add(go); br.Controls.Add(no);
                go.Click += (s, e) =>
                {
                    if (who.SelectedIndex < 0 || what.SelectedIndex < 0) { MessageBox.Show(f, "학생과 평가를 모두 고르세요.", "학생 추가"); return; }
                    var p = (RecogData.Person)who.SelectedItem; bool isExam = what.SelectedIndex < _d.Exams.Count;
                    var n = _d.New(p, isExam ? _d.Exams[what.SelectedIndex] : null, isExam ? null : _d.Settings.PerfAreas[what.SelectedIndex - _d.Exams.Count].Name);
                    if (!isExam && p.Perf == null) { MessageBox.Show(f, "이 학생의 수행평가 파일이 없어 수행 인정점을 넣을 수 없습니다.", "학생 추가"); return; }
                    var same = _d.Entries.FirstOrDefault(x => x.SameTarget(n));
                    if (same == null) { n.Added = true; _d.Entries.Add(n); _d.Sort(); _d.Recalc(); Touch(); same = n; }
                    f.DialogResult = DialogResult.OK; f.Tag = same;
                };
                t.Controls.Add(L("학생", _bold)); t.Controls.Add(who); t.Controls.Add(L("결시한 평가", _bold)); t.Controls.Add(what); t.Controls.Add(ex); t.Controls.Add(br);
                f.Controls.Add(t);
                if (f.ShowDialog(this) == DialogResult.OK) FillList((RecogEntry)f.Tag);
            }
        }

        string DefName(string head, string ext) => MainForm.SafeFileName($"{head}_{_d.Header?.Grade}학년_{_d.Header?.Subject}_{DateTime.Now:yyyyMMdd}{ext}");

        void SaveInput()
        {
            using (var dlg = new SaveFileDialog { Filter = "인정점 입력 (*.json)|*.json", FileName = DefName("인정점입력", ".json"), InitialDirectory = _folder, Title = "인정점 입력 저장 (학생 이름과 사유가 들어 있으니 안전한 곳에 두세요)" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try { Recog.Save(dlg.FileName, _d.Entries.Where(e => e.Reason != null || e.Added)); Saved = true; MessageBox.Show(this, "저장했습니다. 다음에 나이스 파일을 다시 넣고 [불러오기]를 누르면 이어서 할 수 있습니다.\n\n학생 이름과 결시 사유가 들어 있으니, 작업이 끝나면 지우는 것이 안전합니다.", "입력 저장"); }
                catch (Exception ex) { MessageBox.Show(this, "저장하지 못했습니다.\n" + ex.Message, "입력 저장", MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }
        void LoadInput()
        {
            using (var dlg = new OpenFileDialog { Filter = "인정점 입력 (*.json)|*.json", InitialDirectory = _folder, Title = "저장한 인정점 입력 불러오기" })
                if (dlg.ShowDialog(this) == DialogResult.OK) LoadFrom(dlg.FileName);
        }
        public void LoadFrom(string path)
        {
            List<RecogEntry> list;
            try { list = Recog.Load(path); } catch (Exception) { MessageBox.Show(this, "인정점 입력 파일이 아니거나 내용이 깨져 있습니다.", "불러오기", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
            var msg = _d.Merge(list);
            _loading = true; _roundMeans.Checked = _d.RoundMeans; _loading = false;
            Touch(); FillList(null);
            MessageBox.Show(this, msg, "불러오기");
        }
        /// <summary>근거표에 빠졌거나 덜 된 것을 알려 준다.</summary>
        string LeftOver()
        {
            int todo = _d.Entries.Count(e => !e.Skipped && !e.Value.HasValue), docs = _d.Entries.Count(e => e.Value.HasValue && !e.DocsOk);
            return (todo > 0 ? $"\n\n• 아직 계산하지 않은 {todo}건은 넣지 않았습니다." : "") + (docs > 0 ? $"\n\n• 증빙서류 확인 전인 것이 {docs}건 있습니다." : "");
        }
        void SaveEvidence()
        {
            using (var dlg = new SaveFileDialog { Filter = "엑셀 파일 (*.xlsx)|*.xlsx", FileName = DefName("인정점산출근거표", ".xlsx"), InitialDirectory = _folder, Title = "심의용 근거표 저장 위치" })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    ReportWriter.WriteRecogOnly(_d, dlg.FileName, _mask.Checked);
                    if (MessageBox.Show(this, "근거표를 만들었습니다. A4 세로로 바로 인쇄할 수 있습니다." + LeftOver() + "\n\n지금 열어 볼까요?", "근거표", MessageBoxButtons.YesNo) == DialogResult.Yes) Process.Start(new ProcessStartInfo(dlg.FileName) { UseShellExecute = true });
                }
                catch (Exception ex) { MessageBox.Show(this, (ex is IOException || ex.InnerException is IOException ? "같은 이름의 파일이 엑셀에서 열려 있으면 닫고 다시 해 보세요.\n\n" : "근거표를 만들지 못했습니다.\n\n") + ex.Message, "근거표", MessageBoxButtons.OK, MessageBoxIcon.Error); }
            }
        }
    }
}
