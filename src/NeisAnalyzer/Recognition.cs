using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Web.Script.Serialization;

namespace NeisAnalyzer
{
    // ===================== 인정점 =====================
    // 근거: 2026학년도 서울특별시교육청 중학교 학업성적관리 시행지침 제16조⑥, 제22조
    //  - 인정점수 = 기준점수 × 결시 사유별 인정 비율, 소수 셋째 자리에서 한 번만 반올림해 둘째 자리까지
    //  - 기준점수 계산 방법은 학교 학업성적관리규정으로 정하므로, 모든 숫자를 선생님이 고칠 수 있게 둔다.

    public enum RecogMethod
    {
        None,
        ExamRatio,        // 정기시험 결시: 응시한 정기시험 점수 × (결시 시험 평균 ÷ 응시 시험 평균) × 비율
        PerfToExam,       // 정기시험 결시: 수행 점수 합 × (결시 시험 평균 ÷ 수행 평균 합) × 비율
        OtherPerfRatio,   // 수행 결시: 다른 영역 점수 합 × (결시 영역 평균 ÷ 다른 영역 평균 합) × 비율
        ExamToPerf,       // 수행 결시: 기본점수 + (배점 − 기본점수) × 정기시험 득점률 × 비율
        DisabledPerf,     // 신체장애: 기본점수 + (배점 − 기본점수) × 다른 수행 영역 득점률
        BelowLowest,      // 최하점의 차하점: 최하점 − 감점 (0점 아래로는 내려가지 않음)
        BaseTimesRate,    // 기준점수 직접 입력 × 비율
        Direct            // 인정점 직접 입력
    }

    public class RecogReason
    {
        public string Code, Label, Clause, Hint;
        public double? Rate;       // 정해진 비율(%). null이면 직접 입력
        public bool Lowest;        // 최하점의 차하점
        public bool Skip;          // 인정점 대상이 아님
        public bool Disabled;      // 신체장애(수행평가)
        public bool Sensitive;     // 근거표에 사유 이름 대신 조항 번호만 적는다
        public string PrintLabel => Sensitive ? "지침 " + Clause : Label + (string.IsNullOrEmpty(Clause) ? "" : $" ({Clause})");
        public override string ToString() => Label;
    }

    /// <summary>학생 한 명의 평가 하나에 대한 인정점 입력과 계산 결과</summary>
    public class RecogEntry
    {
        public string Sig;                 // 학년도·학기·학년·과목 (다른 과목 자료에 잘못 붙지 않게)
        public int HomeClassNo, Number;
        public string Name;
        public string Exam;                // 정기시험 이름 (수행이면 null)
        public string AreaName;            // 수행 영역 이름 (정기시험이면 null)
        public bool Added;                 // 선생님이 직접 추가한 줄

        public string Reason;              // RecogReason.Code
        public double? Rate;               // 인정 비율(%)
        public RecogMethod Method;
        [ScriptIgnore] public double?[] Inputs = new double?[4];
        /// <summary>저장용: 빈칸이 섞인 숫자 배열은 JSON에서 되읽지 못해 글자로 바꿔 저장한다.</summary>
        public string[] InputTexts
        {
            get { return Inputs.Select(x => x.HasValue ? x.Value.ToString("R", CultureInfo.InvariantCulture) : "").ToArray(); }
            set
            {
                Inputs = new double?[4];
                for (int i = 0; value != null && i < Math.Min(4, value.Length); i++) { double d; if (double.TryParse(value[i], NumberStyles.Float, CultureInfo.InvariantCulture, out d)) Inputs[i] = d; }
            }
        }
        public bool[] Edited = new bool[4];
        public bool DocsOk;                // 결석신고서·증빙서류·학교장 승인 확인
        public double? Neis;               // 나이스에 나온 인정점
        public string Memo;
        public bool RoundMeans;            // 평균을 소수 둘째 자리로 반올림해서 쓸지 (모든 줄이 같은 값)

        // 계산 결과 (저장하지 않음)
        [ScriptIgnore] public double? Value;
        [ScriptIgnore] public string Formula = "";
        [ScriptIgnore] public string Problem;
        [ScriptIgnore] public List<string> Cautions = new List<string>();
        [ScriptIgnore] public bool IsPerf => AreaName != null;
        [ScriptIgnore] public string Target => IsPerf ? "수행 · " + AreaName : Exam;
        [ScriptIgnore] public string Key => HomeClassNo + "/" + Number;
        [ScriptIgnore] public RecogReason ReasonInfo => Recog.Reasons.FirstOrDefault(x => x.Code == Reason);
        [ScriptIgnore] public bool Skipped => ReasonInfo != null && ReasonInfo.Skip;
        public bool SameTarget(RecogEntry o) => Key == o.Key && Exam == o.Exam && AreaName == o.AreaName;
        [ScriptIgnore] public string NeisResult
        {
            get
            {
                if (!Neis.HasValue || !Value.HasValue) return "";
                double d = Math.Round(Math.Abs(Neis.Value - Value.Value), 4);
                return d < 0.005 ? "일치" : d < 0.015 ? "0.01 차이" : $"다름({Neis.Value - Value.Value:+0.00;-0.00})";
            }
        }
    }

    public static class Recog
    {
        public static readonly List<RecogReason> Reasons = new List<RecogReason>
        {
            new RecogReason { Code="10", Rate=80, Label="질병", Clause="제22조④ 10호", Hint="5일 안에 증빙서류를 낸 뒤 학교장 승인을 받은 경우입니다." },
            new RecogReason { Code="10b", Rate=80, Label="감염병이지만 시험을 볼 수 있었음 (별도 고사실 등)", Clause="제22조 해설, 질병 결시에 준함", Hint="독감처럼 별도 고사실에서 볼 수 있었던 경우입니다. 출석은 인정되어도 80%입니다." },
            new RecogReason { Code="12", Rate=80, Label="심한 생리통", Clause="제22조④ 12호", Hint="출석은 인정되어도 인정점은 80%입니다." },
            new RecogReason { Code="11", Rate=80, Label="학교장이 인정한 기타 결석", Clause="제22조④ 11호" },
            new RecogReason { Code="4", Rate=100, Label="법정 감염병·등교 중지", Clause="제22조④ 4호", Hint="5일 안에 증빙서류를 낸 경우입니다. 시험을 볼 수 있었는데 안 봤다면 80% 항목을 고르세요." },
            new RecogReason { Code="9", Rate=100, Label="경조사", Clause="제22조④ 9호" },
            new RecogReason { Code="3", Rate=100, Label="학교·시도·국가 대표 대회·훈련, 교환학습", Clause="제22조④ 3호", Hint="학교장의 허가를 받은 경우입니다." },
            new RecogReason { Code="8", Rate=100, Label="상급학교 진학 시험", Clause="제22조④ 8호", Hint="학업성적관리위원회 심의를 거쳐 학교장이 인정한 소요일에 한합니다." },
            new RecogReason { Code="1", Rate=100, Label="천재지변", Clause="제22조④ 1호" },
            new RecogReason { Code="2", Rate=100, Label="병역 등 공적 의무·공권력 행사", Clause="제22조④ 2호" },
            new RecogReason { Code="5", Rate=100, Sensitive=true, Label="학교폭력 피해학생 보호조치", Clause="제22조④ 5호" },
            new RecogReason { Code="6", Rate=100, Sensitive=true, Label="가정폭력 피해학생 임시보호", Clause="제22조④ 6호" },
            new RecogReason { Code="7", Rate=100, Sensitive=true, Label="가정폭력·아동학대 관련 보호기간", Clause="제22조④ 7호" },
            new RecogReason { Code="13", Lowest=true, Label="미인정 결석", Clause="제22조④ 13호", Hint="그 시험 최하점의 차하점을 줍니다. 몇 점을 뺄지는 학교 규정에 맞게 입력하세요." },
            new RecogReason { Code="14", Lowest=true, Sensitive=true, Label="징계", Clause="제22조④ 14호" },
            new RecogReason { Code="15", Lowest=true, Sensitive=true, Label="법원·보호관찰소 관련, 대안교육 기간", Clause="제22조④ 15호" },
            new RecogReason { Code="16", Lowest=true, Sensitive=true, Label="경찰관서 선도프로그램 참여", Clause="제22조④ 16호" },
            new RecogReason { Code="17", Sensitive=true, Label="학교폭력 피해로 결석 (전담기구 확인)", Clause="제22조④ 17호", Hint="비율은 학교 규정이나 학업성적관리위원회에서 정합니다. 정해진 비율을 입력하세요." },
            new RecogReason { Code="18", Sensitive=true, Label="학교폭력 가해학생 조치", Clause="제22조④ 18호", Hint="비율은 학교 규정이나 학업성적관리위원회에서 정합니다. 정해진 비율을 입력하세요." },
            new RecogReason { Code="19", Sensitive=true, Label="소년분류심사원·소년원 관련", Clause="제22조④ 19호", Hint="비율은 학교 규정이나 학업성적관리위원회에서 정합니다. 정해진 비율을 입력하세요." },
            new RecogReason { Code="20", Sensitive=true, Label="위탁교육기관 위탁생의 재적교 평가 결시", Clause="제22조④ 20호", Hint="비율은 학교 규정이나 학업성적관리위원회에서 정합니다. 정해진 비율을 입력하세요." },
            new RecogReason { Code="21", Label="그 밖의 사유 (비율 직접 입력)", Clause="제22조④ 21호", Hint="비율은 학교 규정이나 학업성적관리위원회에서 정합니다. 정해진 비율을 입력하세요." },
            new RecogReason { Code="D", Disabled=true, Rate=100, Sensitive=true, Label="신체장애로 수행평가 응시 불가", Clause="제16조⑥", Hint="대상 학생과 영역은 학업성적관리위원회 심의를 거쳐 학교장이 정합니다." },
            new RecogReason { Code="X", Skip=true, Label="인정점 대상 아님 (전입생·면제 등)", Clause="", Hint="인정점을 주지 않고, 지금까지처럼 등수·통계에서 제외합니다. 전입생은 학교마다 처리 방식이 달라 이번 버전에서는 계산하지 않습니다." },
        };

        public static IEnumerable<RecogReason> ReasonsFor(bool perf) => Reasons.Where(x => perf || !x.Disabled);

        public static string MethodName(RecogMethod m)
        {
            switch (m)
            {
                case RecogMethod.ExamRatio: return "응시한 정기시험 점수로 (평균점수 비율)";
                case RecogMethod.PerfToExam: return "수행평가 점수로 (평균점수 비율)";
                case RecogMethod.OtherPerfRatio: return "다른 수행 영역 점수로 (평균점수 비율)";
                case RecogMethod.ExamToPerf: return "정기시험 득점률로 (기본점수 포함)";
                case RecogMethod.DisabledPerf: return "신체장애: 다른 수행 영역 득점률로";
                case RecogMethod.BelowLowest: return "최하점의 차하점";
                case RecogMethod.BaseTimesRate: return "기준점수를 직접 입력 (× 비율)";
                case RecogMethod.Direct: return "인정점을 직접 입력";
                default: return "";
            }
        }

        public static RecogMethod[] MethodsFor(bool perf) => perf
            ? new[] { RecogMethod.Direct, RecogMethod.BaseTimesRate, RecogMethod.OtherPerfRatio, RecogMethod.ExamToPerf, RecogMethod.DisabledPerf, RecogMethod.BelowLowest }
            : new[] { RecogMethod.ExamRatio, RecogMethod.PerfToExam, RecogMethod.BelowLowest, RecogMethod.BaseTimesRate, RecogMethod.Direct };

        public static bool UsesRate(RecogMethod m) => m != RecogMethod.BelowLowest && m != RecogMethod.Direct && m != RecogMethod.DisabledPerf && m != RecogMethod.None;

        public static string[] InputLabels(RecogEntry e)
        {
            switch (e.Method)
            {
                case RecogMethod.ExamRatio: return new[] { "응시한 시험의 점수", "응시한 시험의 과목평균", "결시한 시험의 과목평균" };
                case RecogMethod.PerfToExam: return new[] { "응시한 수행 영역 점수의 합", "그 영역들의 평균의 합", "결시한 시험의 과목평균" };
                case RecogMethod.OtherPerfRatio: return new[] { "다른 수행 영역 점수의 합", "그 영역들의 평균의 합", "결시한 영역의 평균" };
                case RecogMethod.ExamToPerf: return new[] { "결시한 영역의 기본점수", "결시한 영역의 배점", "응시한 정기시험 점수의 합", "응시한 정기시험 배점의 합" };
                case RecogMethod.DisabledPerf: return new[] { "해당 영역의 기본점수", "해당 영역의 배점", "다른 수행 영역 점수의 합", "다른 수행 영역 배점의 합" };
                case RecogMethod.BelowLowest: return new[] { e.IsPerf ? "이 영역의 최하점" : "이 시험의 최하점", "최하점에서 뺄 점수 (학교 규정)" };
                case RecogMethod.BaseTimesRate: return new[] { "기준점수" };
                case RecogMethod.Direct: return new[] { "인정점" };
                default: return new string[0];
            }
        }

        /// <summary>인쇄용 근거표에 쓰는 짧은 이름 (InputLabels와 같은 순서)</summary>
        public static string[] ShortLabels(RecogEntry e)
        {
            switch (e.Method)
            {
                case RecogMethod.ExamRatio: return new[] { "점수", "응시 평균", "결시 평균" };
                case RecogMethod.PerfToExam: return new[] { "수행 합", "수행 평균", "결시 평균" };
                case RecogMethod.OtherPerfRatio: return new[] { "다른 영역", "그 평균", "결시 평균" };
                case RecogMethod.ExamToPerf: return new[] { "기본점수", "배점", "정기시험 점수 합", "정기시험 배점 합" };
                case RecogMethod.DisabledPerf: return new[] { "기본점수", "배점", "다른 영역 점수 합", "다른 영역 배점 합" };
                case RecogMethod.BelowLowest: return new[] { "최하점", "뺀 점수" };
                default: return InputLabels(e);
            }
        }

        public static string Num(double v) => v.ToString("0.####", CultureInfo.InvariantCulture);

        // ---------- 입력 저장·불러오기 ----------
        public static void Save(string path, IEnumerable<RecogEntry> entries)
        {
            File.WriteAllText(path, new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Serialize(entries.ToList()), new UTF8Encoding(true));
        }
        public static List<RecogEntry> Load(string path)
        {
            var list = new JavaScriptSerializer { MaxJsonLength = int.MaxValue }.Deserialize<List<RecogEntry>>(File.ReadAllText(path, Encoding.UTF8)) ?? new List<RecogEntry>();
            foreach (var e in list)
            {
                var d = new bool[4];
                if (e.Edited != null) Array.Copy(e.Edited, d, Math.Min(4, e.Edited.Length));
                e.Edited = d;
            }
            return list.Where(e => e.Exam != null || e.AreaName != null).ToList();
        }
    }

    /// <summary>넣은 파일에서 결시생을 찾고, 인정점 계산에 필요한 점수·평균을 준비하고, 계산한다.</summary>
    public class RecogData
    {
        public class Person
        {
            public int Unit, HomeClassNo, Number; public string Name;
            public PerfRow Perf;
            public Dictionary<string, AnswerRow> Exams = new Dictionary<string, AnswerRow>();
            public HashSet<string> TableExempt = new HashSet<string>();
            public Dictionary<string, double> TableScore = new Dictionary<string, double>();
            public string Key => HomeClassNo + "/" + Number;
            public bool PerfAllExempt => Perf != null && Perf.Exempt.Length > 0 && Perf.Exempt.All(x => x);
            public override string ToString() => $"{HomeClassNo}반 {Number}번 {Name}";
        }
        public class Mean { public string Name; public double? Value, Min; public double Max; public int N; public double Sum; public string Warn; public string Source; public bool Partial; }

        public string Sig;
        public bool Lecture;
        public ExamHeader Header;
        public AnalysisSettings Settings;
        /// <summary>false(처음 값): 평균을 반올림하지 않고 계산. true: 지침 예시처럼 소수 둘째 자리로 반올림한 평균을 쓴다.</summary>
        public bool RoundMeans;
        public List<string> Exams = new List<string>();
        public Dictionary<string, Person> People = new Dictionary<string, Person>();
        public Dictionary<string, Mean> ExamMeans = new Dictionary<string, Mean>();
        public List<Mean> AreaMeans = new List<Mean>();
        public List<RecogEntry> Entries = new List<RecogEntry>();
        public List<string> Dropped = new List<string>();     // 지금 명단과 맞지 않아 쓰지 않은 입력
        List<DetectedFile> _ok;

        public static string SigOf(ExamHeader h) => h == null ? "" : $"{h.Year}-{h.Semester}-{h.Grade}-{h.Subject}";

        /// <param name="existing">지금까지 선생님이 입력한 줄. 과목과 이름이 맞는 것만 이어서 쓴다.</param>
        public static RecogData Build(IEnumerable<DetectedFile> files, AnalysisSettings s, IEnumerable<RecogEntry> existing)
        {
            var d = new RecogData { Settings = s, _ok = files.Where(f => f.Kind != NeisFileKind.Unknown).ToList() };
            d.Header = d._ok.FirstOrDefault(f => f.Kind == NeisFileKind.AnswerSheet || f.Kind == NeisFileKind.PerfSheet)?.Header;
            d.Sig = SigOf(d.Header);
            d.Lecture = Analyzer.IsLectureMode(d._ok);
            d.LoadPeople();
            var auto = d.FindAbsent();
            foreach (var e in existing ?? new RecogEntry[0])
            {
                if (e.Sig != d.Sig) continue;                       // 다른 과목·학기 입력은 그대로 남겨 두고 여기서는 쓰지 않는다
                Person p;
                string who = $"{e.HomeClassNo}반 {e.Number}번 ({e.Target})";
                if (!d.People.TryGetValue(e.Key, out p)) { d.Dropped.Add($"{who}: 지금 넣은 파일의 명단에 없습니다."); continue; }
                if (p.Name != e.Name) { d.Dropped.Add($"{who}: 이름이 입력할 때와 다릅니다."); continue; }
                if (e.IsPerf ? !s.PerfAreas.Any(a => a.Name == e.AreaName) : !d.Exams.Contains(e.Exam)) { d.Dropped.Add($"{who}: 그 평가의 파일이 없습니다."); continue; }
                if (!e.Added && e.Reason == null && !auto.Any(a => a.SameTarget(e))) continue;   // 나중에 넣은 파일에 점수가 있어 결시생이 아닌 것으로 밝혀짐
                if (!d.Entries.Any(x => x.SameTarget(e))) d.Entries.Add(e);
            }
            foreach (var a in auto) if (!d.Entries.Any(x => x.SameTarget(a))) d.Entries.Add(a);
            d.SetRoundMeans(d.Entries.Any(e => e.RoundMeans));
            d.Sort();
            d.Recalc();
            return d;
        }

        public void SetRoundMeans(bool on) { RoundMeans = on; foreach (var e in Entries) e.RoundMeans = on; }
        double? MeanOf(double sum, int n) { if (n == 0) return null; double m = (double)((decimal)sum / n); return RoundMeans ? Rounding.Round(m, 2) : m; }

        /// <summary>저장해 둔 입력을 지금 명단에 합친다. 과목·이름이 다른 줄은 쓰지 않는다.</summary>
        public string Merge(List<RecogEntry> saved)
        {
            int n = 0; var bad = new List<string>();
            foreach (var e in saved)
            {
                string who = $"{e.HomeClassNo}반 {e.Number}번 ({e.Target})"; Person p;
                if (e.Sig != Sig) { bad.Add($"{who}: 학기·학년·과목이 다릅니다."); continue; }
                if (!People.TryGetValue(e.Key, out p) || p.Name != e.Name) { bad.Add($"{who}: 지금 명단과 이름이 맞지 않습니다."); continue; }
                if (e.IsPerf ? AreaIndex(e.AreaName) < 0 || p.Perf == null : !Exams.Contains(e.Exam)) { bad.Add($"{who}: 그 평가의 파일이 없습니다."); continue; }
                Entries.RemoveAll(x => x.SameTarget(e)); Entries.Add(e); n++;
            }
            if (n > 0) SetRoundMeans(saved.Any(e => e.Sig == Sig && e.RoundMeans));
            Sort(); Recalc();
            return $"{n}건을 불러왔습니다." + (bad.Count == 0 ? "" : $"\n\n쓰지 않은 것 {bad.Count}건:\n" + string.Join("\n", bad.Take(10)));
        }

        public void Sort() { Entries = Entries.OrderBy(e => e.IsPerf ? 1 : 0).ThenBy(e => e.HomeClassNo).ThenBy(e => e.Number).ThenBy(e => e.IsPerf ? AreaIndex(e.AreaName) : Exams.IndexOf(e.Exam)).ToList(); }
        public int AreaIndex(string name) => Settings.PerfAreas.FindIndex(a => a.Name == name);

        void LoadPeople()
        {
            Person Get(int unit, int home, int num, string name)
            {
                Person p; string k = home + "/" + num;
                if (!People.TryGetValue(k, out p)) People[k] = p = new Person { Unit = unit, HomeClassNo = home, Number = num, Name = name };
                return p;
            }
            foreach (var f in _ok.Where(f => f.Kind == NeisFileKind.PerfSheet).GroupBy(f => f.Header.ClassNo.Value).Select(g => g.First()))
                foreach (var row in f.Perf.Rows) Get(Lecture ? f.Perf.ClassNo : row.HomeClassNo, row.HomeClassNo, row.Number, row.Name).Perf = row;
            foreach (var f in AnswerFiles())
                foreach (var row in f.Answer.Rows) Get(Lecture ? f.Answer.ClassNo : row.HomeClassNo, row.HomeClassNo, row.Number, row.Name).Exams[f.Header.ExamName ?? "지필고사"] = row;
            foreach (var f in AnswerFiles())
                foreach (var row in f.Answer.Absent) Get(Lecture ? f.Answer.ClassNo : row.HomeClassNo, row.HomeClassNo, row.Number, row.Name);
            Exams = AnswerFiles().Select(f => f.Header.ExamName ?? "지필고사").Distinct().OrderBy(e => Settings.ExamOrderKey(e)).ToList();
            if (!Lecture)
                foreach (var e in Exams)
                {
                    var t = TableOf(e); if (t == null) continue;
                    foreach (var cls in t.Cells) foreach (var cell in cls.Value)
                    {
                        Person p; if (!People.TryGetValue(cls.Key + "/" + cell.Key, out p)) continue;
                        if (cell.Value.Exempt) p.TableExempt.Add(e);
                        else if (cell.Value.Score.HasValue && !p.Exams.ContainsKey(e)) p.TableScore[e] = cell.Value.Score.Value;
                    }
                }
        }
        IEnumerable<DetectedFile> AnswerFiles() => _ok.Where(f => f.Kind == NeisFileKind.AnswerSheet).GroupBy(f => (f.Header.ExamName ?? "지필고사", f.Header.ClassNo.Value)).Select(g => g.First());
        ScoreTableFile TableOf(string exam)
        {
            var tables = _ok.Where(f => f.Kind == NeisFileKind.ScoreTable).Select(f => f.Table).ToList();
            return tables.FirstOrDefault(t => t.Header.ExamName == exam) ?? (tables.Count == 1 && Exams.Count == 1 ? tables[0] : null);
        }

        /// <summary>그 반의 정오표를 넣었는데 그 안에 없는 학생, 수행 점수가 빈칸인 학생을 찾는다. 면제 학생은 넣지 않는다.</summary>
        List<RecogEntry> FindAbsent()
        {
            var list = new List<RecogEntry>();
            var loaded = new HashSet<string>(AnswerFiles().Select(f => (f.Header.ExamName ?? "지필고사") + "|" + f.Header.ClassNo.Value));
            foreach (var p in People.Values)
            {
                if (p.PerfAllExempt) continue;
                foreach (var e in Exams)
                    if (!p.Exams.ContainsKey(e) && loaded.Contains(e + "|" + p.Unit) && !p.TableExempt.Contains(e))
                        list.Add(New(p, e, null));
                if (p.Perf != null)
                    for (int i = 0; i < Settings.PerfAreas.Count && i < p.Perf.Scores.Length; i++)
                        if (!p.Perf.Scores[i].HasValue && !p.Perf.Exempt[i] && AreaHasAnyScore(i)) list.Add(New(p, null, Settings.PerfAreas[i].Name));
            }
            return list;
        }
        // 아직 아무도 점수를 넣지 않은 영역(평가 전)은 결시로 보지 않는다
        bool AreaHasAnyScore(int i) => People.Values.Any(p => p.Perf != null && i < p.Perf.Scores.Length && p.Perf.Scores[i].HasValue);

        public RecogEntry New(Person p, string exam, string area)
        {
            var e = new RecogEntry { Sig = Sig, HomeClassNo = p.HomeClassNo, Number = p.Number, Name = p.Name, Exam = exam, AreaName = area };
            double t; if (exam != null && p.TableScore.TryGetValue(exam, out t)) e.Neis = t;   // 일람표에는 점수가 있고 정오표에는 없으면 나이스에 이미 넣은 인정점일 수 있다
            return e;
        }

        // ---------- 평균·최하점 ----------
        void BuildMeans()
        {
            // 이미 0점 등으로 적혀 있는 결시생을 직접 추가한 경우, 그 점수는 응시생 평균에서 뺀다
            bool Excluded(Person p, string exam, string area) => Entries.Any(e => !e.Skipped && e.Key == p.Key && e.Exam == exam && e.AreaName == area);
            ExamMeans.Clear(); AreaMeans.Clear();
            foreach (var e in Exams)
            {
                var files = AnswerFiles().Where(f => (f.Header.ExamName ?? "지필고사") == e).ToList();
                var totals = People.Values.Where(p => p.Exams.ContainsKey(e) && !Excluded(p, e, null)).Select(p => p.Exams[e].Total).ToList();
                double sum = totals.Sum(); int n = totals.Count; double? min = n > 0 ? totals.Min() : (double?)null;
                var t = TableOf(e);
                var have = new HashSet<int>(files.Select(f => f.Header.ClassNo.Value));
                var extra = t == null ? new List<ClassStat>() : t.Stats.Values.Where(c => !have.Contains(c.ClassNo) && c.Count > 0 && c.Sum.HasValue).ToList();
                foreach (var c in extra)
                {
                    sum += c.Sum.Value; n += c.Count.Value;
                    foreach (var cell in t.Cells[c.ClassNo].Values) if (cell.Score.HasValue && (!min.HasValue || cell.Score < min)) min = cell.Score;
                }
                string u = Lecture ? "강의실" : "반";
                // 지침: 나이스의 평균은 시험을 본 학생 수로 구하고, 나중에 전출해도 바뀌지 않는다 → 정오표에서 빠진 응시생이 없는지 살핀다
                var gaps = t == null ? new List<string>() : files.Select(f => new { f.Header.ClassNo.Value, N = f.Answer.Rows.Count }).Where(x => t.Stats.ContainsKey(x.Value) && t.Stats[x.Value].Count.HasValue && t.Stats[x.Value].Count.Value > x.N).Select(x => $"{x.Value}{u} 일람표 응시생 {t.Stats[x.Value].Count}명, 정오표 {x.N}명").ToList();
                ExamMeans[e] = new Mean
                {
                    Name = e, N = n, Min = min, Max = files[0].Answer.TotalMax > 0 ? files[0].Answer.TotalMax : 100,
                    Value = MeanOf(sum, n), Sum = sum,
                    Partial = t == null,
                    Warn = gaps.Count == 0 ? null : $"{e}: {string.Join(" / ", gaps)}. 시험을 본 뒤 전출한 학생이 빠졌을 수 있습니다. 그 학생까지 넣은 '총점/인원'을 평균 칸에 적으세요.",
                    Source = extra.Count > 0 ? $"정오표 {have.Count}개 {u} + 일람표 {extra.Count}개 {u}, 응시생 {n}명" : $"정오표 {have.Count}개 {u}({string.Join("·", have.OrderBy(x => x))}), 응시생 {n}명"
                };
            }
            var perfClasses = People.Values.Where(p => p.Perf != null).Select(p => p.Unit).Distinct().OrderBy(x => x).ToList();
            for (int i = 0; i < Settings.PerfAreas.Count; i++)
            {
                int k = i; string area = Settings.PerfAreas[i].Name;
                var v = People.Values.Where(p => p.Perf != null && k < p.Perf.Scores.Length && p.Perf.Scores[k].HasValue && !Excluded(p, null, area)).Select(p => p.Perf.Scores[k].Value).ToList();
                AreaMeans.Add(new Mean { Name = area, N = v.Count, Max = Settings.PerfAreas[i].Max, Min = v.Count > 0 ? v.Min() : (double?)null, Partial = true, Value = MeanOf((double)v.Sum(x => (decimal)x), v.Count), Sum = (double)v.Sum(x => (decimal)x), Source = $"수행평가 {perfClasses.Count}개 {(Lecture ? "강의실" : "반")}({string.Join("·", perfClasses)}), {v.Count}명" });
            }
        }

        // ---------- 자동으로 채울 값 ----------
        public double?[] AutoInputs(RecogEntry e)
        {
            var r = new double?[4];
            Person p; if (!People.TryGetValue(e.Key, out p)) return r;
            bool Pending(string exam, string area) => Entries.Any(x => !x.Skipped && x.Key == e.Key && x.Exam == exam && x.AreaName == area);
            var taken = Exams.Where(x => x != e.Exam && p.Exams.ContainsKey(x) && !Pending(x, null)).ToList();
            var areas = new List<int>();
            if (p.Perf != null)
                for (int i = 0; i < Settings.PerfAreas.Count && i < p.Perf.Scores.Length; i++)
                    if (p.Perf.Scores[i].HasValue && Settings.PerfAreas[i].Name != e.AreaName && !Pending(null, Settings.PerfAreas[i].Name)) areas.Add(i);
            double? Sum(IEnumerable<double?> v) { decimal s = 0; int n = 0; foreach (var x in v) { if (!x.HasValue) return null; s += (decimal)x.Value; n++; } return n == 0 ? (double?)null : (double)s; }
            double? target = e.IsPerf ? (AreaIndex(e.AreaName) < 0 ? null : AreaMeans[AreaIndex(e.AreaName)].Value) : ExamMeans[e.Exam].Value;
            switch (e.Method)
            {
                case RecogMethod.ExamRatio:
                    r[0] = Sum(taken.Select(x => (double?)p.Exams[x].Total)); r[1] = Sum(taken.Select(x => ExamMeans[x].Value)); r[2] = target; break;
                case RecogMethod.PerfToExam:
                case RecogMethod.OtherPerfRatio:
                    r[0] = Sum(areas.Select(i => p.Perf.Scores[i])); r[1] = Sum(areas.Select(i => AreaMeans[i].Value)); r[2] = target; break;
                case RecogMethod.ExamToPerf:
                    r[1] = Settings.PerfAreas[AreaIndex(e.AreaName)].Max; r[2] = Sum(taken.Select(x => (double?)p.Exams[x].Total)); r[3] = Sum(taken.Select(x => (double?)ExamMeans[x].Max)); break;
                case RecogMethod.DisabledPerf:
                    r[1] = Settings.PerfAreas[AreaIndex(e.AreaName)].Max; r[2] = Sum(areas.Select(i => p.Perf.Scores[i])); r[3] = Sum(areas.Select(i => (double?)Settings.PerfAreas[i].Max)); break;
                case RecogMethod.BelowLowest:
                    r[0] = e.IsPerf ? AreaMeans[AreaIndex(e.AreaName)].Min : ExamMeans[e.Exam].Min; break;
            }
            return r;
        }

        /// <summary>사유를 골랐을 때 비율과 계산 방법의 처음 값을 정한다.</summary>
        public void ApplyReason(RecogEntry e, string code)
        {
            e.Reason = code;
            var r = e.ReasonInfo;
            e.Inputs = new double?[4]; e.Edited = new bool[4];
            e.Rate = r == null ? null : r.Rate;
            if (r == null || r.Skip) { e.Method = RecogMethod.None; Recalc(); return; }
            if (r.Lowest) e.Method = RecogMethod.BelowLowest;
            else if (e.IsPerf) e.Method = r.Disabled ? RecogMethod.DisabledPerf : RecogMethod.Direct;   // 수행은 학교·과목마다 달라서 직접 입력이 처음 값
            else
            {
                e.Method = RecogMethod.ExamRatio;
                if (!AutoInputs(e)[0].HasValue) { e.Method = RecogMethod.PerfToExam; if (!AutoInputs(e)[0].HasValue) e.Method = RecogMethod.BaseTimesRate; }
            }
            Recalc();
        }
        public void ChangeMethod(RecogEntry e, RecogMethod m) { if (e.Method == m) return; e.Method = m; e.Inputs = new double?[4]; e.Edited = new bool[4]; Recalc(); }

        public double MaxOf(RecogEntry e) => e.IsPerf ? Settings.PerfAreas[AreaIndex(e.AreaName)].Max : ExamMeans[e.Exam].Max;

        public void Recalc() { BuildMeans(); foreach (var e in Entries) Calc(e); }

        void Calc(RecogEntry e)
        {
            e.Value = null; e.Formula = ""; e.Problem = null; e.Cautions = new List<string>();
            var reason = e.ReasonInfo;
            if (reason == null) { e.Problem = "결시 사유를 고르세요"; return; }
            if (reason.Skip) return;
            if (e.Method == RecogMethod.None) { e.Problem = "계산 방법을 고르세요"; return; }
            var auto = AutoInputs(e);
            for (int i = 0; i < 4; i++) if (!e.Edited[i]) e.Inputs[i] = auto[i];
            var labels = Recog.InputLabels(e);
            for (int i = 0; i < labels.Length; i++)
            {
                if (!e.Inputs[i].HasValue) { e.Problem = $"숫자를 입력하세요: {labels[i]}"; return; }
                if (e.Inputs[i] < 0) { e.Problem = $"0보다 작을 수 없습니다: {labels[i]}"; return; }
            }
            bool useRate = Recog.UsesRate(e.Method);
            if (useRate && !e.Rate.HasValue) { e.Problem = "인정 비율을 입력하세요"; return; }
            if (useRate && (e.Rate < 0 || e.Rate > 100)) { e.Problem = "인정 비율은 0~100 사이여야 합니다"; return; }
            decimal A = D(e.Inputs[0]), B = D(e.Inputs[1]), C = D(e.Inputs[2]), E = D(e.Inputs[3]), rate = useRate ? (decimal)e.Rate.Value / 100m : 1m;
            string a = S(e.Inputs[0]), b = S(e.Inputs[1]), c = S(e.Inputs[2]), x = S(e.Inputs[3]), pct = useRate ? $" × {Recog.Num(e.Rate.Value)}%" : "";
            decimal raw; decimal? basis = null; string f;
            switch (e.Method)
            {
                case RecogMethod.ExamRatio:
                case RecogMethod.PerfToExam:
                case RecogMethod.OtherPerfRatio:
                    if (B == 0) { e.Problem = $"0으로 나눌 수 없습니다: {labels[1]}"; return; }
                    basis = A * C / B; raw = A * C * rate / B; f = $"{a} × {c} ÷ {b}{pct}"; break;
                case RecogMethod.ExamToPerf:
                case RecogMethod.DisabledPerf:
                    if (E == 0) { e.Problem = $"0으로 나눌 수 없습니다: {labels[3]}"; return; }
                    if (A > B) { e.Problem = "기본점수가 배점보다 큽니다"; return; }
                    if (C > E) { e.Problem = $"배점의 합보다 큽니다: {labels[2]}"; return; }
                    raw = A + (B - A) * C * rate / E; f = $"{a} + ({b} − {a}) × {c} ÷ {x}{pct}"; break;
                case RecogMethod.BelowLowest:
                    raw = Math.Max(0m, A - B); f = $"{a} − {b}"; break;
                case RecogMethod.BaseTimesRate: basis = A; raw = A * rate; f = $"{a}{pct}"; break;
                default: raw = A; f = "직접 입력"; break;
            }
            decimal max = (decimal)MaxOf(e);
            raw = Math.Round(raw, 9);   // 평균이 딱 나누어지지 않을 때 생기는 10억분의 1점 미만의 계산 오차만 없앤다
            decimal v = Math.Round(raw, 2, MidpointRounding.AwayFromZero);   // 반올림은 여기서 한 번만
            if (e.Method == RecogMethod.Direct) e.Formula = $"직접 입력 {v:0.00}점";
            else
            {
                var shown = decimal.Round(raw, 4, MidpointRounding.ToEven);
                e.Formula = $"{f} = {(v == raw ? "" : (shown == raw ? "" : "약 ") + shown.ToString("0.####", CultureInfo.InvariantCulture) + " → ")}{v:0.00}점";
            }
            if (e.Method == RecogMethod.BelowLowest && A < B) e.Formula += " (0점보다 낮아지지 않음)";
            if (max > 0 && v > max)
            {
                if (e.Method == RecogMethod.Direct) { e.Problem = $"만점({max:0.##}점)보다 큽니다"; return; }
                v = max; e.Formula += $" → 만점을 넘을 수 없어 {max:0.##}점";
            }
            else if (basis.HasValue && max > 0 && basis > max && useRate && e.Rate < 100)
                e.Cautions.Add($"기준점수({decimal.Round(basis.Value, 2):0.##}점)가 만점을 넘습니다. 기준점수도 만점까지만 인정하는지 학교 규정을 확인하세요.");
            e.Value = (double)v;
            if (e.Method == RecogMethod.PerfToExam) e.Cautions.Add("이 계산식이 우리 학교 학업성적관리규정과 같은지 확인하세요.");
            if (e.IsPerf && e.Method != RecogMethod.Direct) e.Cautions.Add("이 계산식이 과목 평가계획과 같은지 확인하세요.");
            if (e.Method == RecogMethod.BaseTimesRate && !e.IsPerf) e.Cautions.Add("같은 학기에 쓸 점수가 없으면 학업성적관리위원회 심의로 기준점수를 정합니다.");
            if (reason.Lowest != (e.Method == RecogMethod.BelowLowest) && e.Method != RecogMethod.Direct) e.Cautions.Add(reason.Lowest ? "이 사유는 지침상 '최하점의 차하점'입니다. 다른 방법을 쓰는 이유를 메모에 적어 두세요." : "'최하점의 차하점'은 미인정 결석·징계 등에 쓰는 방법입니다. 사유를 다시 확인하세요.");
            if (useRate && reason.Rate.HasValue && Math.Abs(reason.Rate.Value - e.Rate.Value) > 1e-9) e.Cautions.Add($"이 사유의 지침 비율은 {reason.Rate:0.##}%인데 {e.Rate:0.##}%로 바꾸었습니다.");
            if (!e.IsPerf && e.Method != RecogMethod.Direct && e.Method != RecogMethod.BaseTimesRate)
                foreach (var m in ExamMeans.Values.Where(x => x.Warn != null && (x.Name == e.Exam || e.Method == RecogMethod.ExamRatio))) e.Cautions.Add(m.Warn);
            bool usesMean = e.Method == RecogMethod.ExamRatio || e.Method == RecogMethod.PerfToExam || e.Method == RecogMethod.OtherPerfRatio;
            if (usesMean && (!e.Edited[1] || !e.Edited[2]))
            {
                bool partial = e.IsPerf || e.Method == RecogMethod.PerfToExam || ExamMeans.Values.Any(m => m.Partial);
                if (partial) e.Cautions.Add("학년 모든 반을 넣었는지 확인하세요. 빠진 반이 있으면 평균 칸에 총점/인원을 적으세요(예: 5234/88).");
            }
            if (e.Method == RecogMethod.BelowLowest && !e.Edited[0]) e.Cautions.Add("최하점은 넣은 파일에서 찾은 값입니다. 학년 모든 반을 넣었는지 확인하세요.");
        }
        static decimal D(double? v) => v.HasValue ? (decimal)v.Value : 0m;
        static string S(double? v) => v.HasValue ? Recog.Num(v.Value) : "";
    }
}
