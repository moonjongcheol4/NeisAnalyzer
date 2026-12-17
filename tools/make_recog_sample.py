# -*- coding: utf-8 -*-
"""인정점 시험용 가짜 자료: 다른 가짜 예시 폴더를 복사해 결시생을 만든다.
사용법: python make_recog_sample.py <원본 폴더> <출력 폴더> <결시 목록>
  결시 목록 예: 기말:1-4,중간:2-3,수행2:3-5      (고사 이름 일부:반-번호, 수행N은 N번째 영역)
"""
import glob, os, re, sys, openpyxl

def main(src, out, spec):
    os.makedirs(out, exist_ok=True)
    ab = []
    for x in spec.split(","):
        k, v = x.split(":"); c, n = map(int, v.split("-")); ab.append((k, c, n))
    for f in sorted(glob.glob(os.path.join(src, "*.xlsx"))):
        wb = openpyxl.load_workbook(f); ws = wb.active
        head = " ".join(str(c.value) for r in ws.iter_rows(min_row=1, max_row=7) for c in r if c.value)
        for k, c, n in ab:
            if "정오표" in head and k in head and re.search(rf"학년\s+{c}반", head):
                for r in range(1, ws.max_row + 1):
                    if any(re.fullmatch(rf"{c}\s*/\s*{n}", str(x.value or "").strip()) for x in ws[r]): ws.delete_rows(r); break
                else: raise SystemExit(f"못 찾음 {k} {c}-{n}")
            elif "일람표" in head and "수행평가" not in head and k in head:
                h = next(r for r in range(1, 12) if re.sub(r"\s", "", str(ws.cell(r, 2).value or "")) == "반번호")
                col = next(x for x in range(3, ws.max_column + 1) if ws.cell(h, x).value == c)
                rows = {re.sub(r"\s", "", str(ws.cell(r, 2).value)): r for r in range(h + 1, ws.max_row + 1) if ws.cell(r, 2).value is not None}
                ws.cell(rows[str(n)], col).value = None
                v = [ws.cell(r, col).value for a, r in rows.items() if a.isdigit() and isinstance(ws.cell(r, col).value, (int, float))]
                ws.cell(rows["응시생수"], col).value = f"{len(v)} 명"; ws.cell(rows["총점"], col).value = sum(v); ws.cell(rows["평균"], col).value = int(sum(v) / len(v) * 10 + 0.5) / 10
            elif "수행평가" in head and k.startswith("수행") and re.search(rf"학년\s+{c}\s*강의실", head):
                hr = next(r for r in range(1, 20) if any("반/번호" in re.sub(r"\s", "", str(x.value or "")) for x in ws[r]))
                areas = [x.column for x in ws[hr] if "만점" in str(x.value or "")]
                r = next(r for r in range(hr + 1, ws.max_row + 1) if any(re.fullmatch(rf"{c}\s*/\s*{n}", str(x.value or "").strip()) for x in ws[r]))
                col = areas[int(k[2:]) - 1]; old = ws.cell(r, col).value; ws.cell(r, col).value = None
                for x in ws[hr]:
                    if re.sub(r"\s", "", str(x.value or "")).startswith("합계"): ws.cell(r, x.column).value -= old
        wb.save(os.path.join(out, os.path.basename(f)))

if __name__ == "__main__":
    main(*sys.argv[1:4])
