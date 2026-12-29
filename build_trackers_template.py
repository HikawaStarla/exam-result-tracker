"""
Exam result tracker TEMPLATE (generic subject, dummy data).

Overview columns:
  A=Date | B=Paper(dropdown) | C=Score | D=Max Score | E=Percentage%(formula)
  F=Grade(dropdown) | G=Year | H=_Label(hidden)

Paper subsheet visible columns:
  A=Date | B=Score | C=Max Score | D=Percentage% | E=Grade | F=Year
  (FILTER+SORT spill from Overview, anchor at row 2)

Paper subsheet hidden col G: "Pct Grade" label string for chart data labels.

Chart: single line series (col D, black line) with per-point coloured markers
  injected via dPt XML post-processing.
  A* = blue (#1F6FEB), A = green (#2DA44E), B = yellow (#F1D084), C = red (#D93F0B)
  Data labels from col G ("63% C").

patch_chart_phantoms() strips 0-value numCache pts so phantom line extensions
  don't appear. patch_dpt_colors() injects <c:dPt> per-point colour overrides.
"""

import xlsxwriter, zipfile, re, io, os
from datetime import date

# ── Data ────────────────────────────────────────────────────────────────────
# TEMPLATE: dummy data only. Replace the paper names and rows with your own.
# Tuple format per row: (attempt_date, score, max_score, grade, exam_year)
# Grades: 'A*', 'A', 'B', 'C'
subject_data = {
    'Paper 1': [
        (date(2026, 1,  5), 58, 100, 'C',  2020),
        (date(2026, 1, 12), 64, 100, 'B',  2021),
        (date(2026, 1, 19), 72, 100, 'A',  2022),
        (date(2026, 1, 26), 81, 100, 'A*', 2023),
    ],
    'Paper 2': [
        (date(2026, 1,  6), 55, 100, 'C',  2020),
        (date(2026, 1, 13), 66, 100, 'B',  2021),
        (date(2026, 1, 20), 74, 100, 'A',  2022),
    ],
    'Paper 3': [
        (date(2026, 1,  7), 60, 100, 'B',  2021),
        (date(2026, 1, 21), 78, 100, 'A',  2022),
    ],
    'Combined': [
        (date(2026, 1,  8), 173, 300, 'B', 2021),
        (date(2026, 1, 22), 224, 300, 'A', 2022),
    ],
}

# ── Grade → marker colour map ────────────────────────────────────────────────
GRADE_COLORS = {
    'A*': '1F6FEB',   # blue
    'A':  '2DA44E',   # green
    'B':  'F1D084',   # yellow/amber
    'C':  'D93F0B',   # red
}

# Registry: sheet_name -> list of grades in date-sorted order (populated by build())
_SHEET_GRADES: dict[str, list[str]] = {}

def _dpt_xml(idx: int, hex_color: str) -> str:
    """Single <c:dPt> block that overrides marker fill/border for one data point."""
    return (
        f'<c:dPt>'
        f'<c:idx val="{idx}"/>'
        f'<c:invertIfNegative val="0"/>'
        f'<c:marker>'
        f'<c:symbol val="circle"/>'
        f'<c:size val="7"/>'
        f'<c:spPr>'
        f'<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:srgbClr val="{hex_color}"/>'
        f'</a:solidFill>'
        f'<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:solidFill>'
        f'<a:srgbClr val="{hex_color}"/>'
        f'</a:solidFill>'
        f'</a:ln>'
        f'</c:spPr>'
        f'</c:marker>'
        f'</c:dPt>'
    )

# ── Combined post-processor: phantom strip + dPt colour injection ─────────────
def patch_chart_phantoms(path):
    with open(path, 'rb') as fh:
        raw = fh.read()
    buf = io.BytesIO()
    # We need a chart counter to map chart files to sheet grades
    chart_idx = [0]
    sheet_names = list(_SHEET_GRADES.keys())

    with zipfile.ZipFile(io.BytesIO(raw), 'r') as zr:
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zw:
            # Sort chart files so chart1 -> sheet[0], chart2 -> sheet[1], etc.
            items = sorted(zr.infolist(), key=lambda i: i.filename)
            for item in items:
                data = zr.read(item.filename)
                if 'xl/charts/chart' in item.filename and item.filename.endswith('.xml'):
                    sheet_idx = chart_idx[0]
                    grades = sheet_names[sheet_idx] if sheet_idx < len(sheet_names) else None
                    data = _fix_xml(data.decode(), grades).encode()
                    chart_idx[0] += 1
                zw.writestr(item, data)
    with open(path, 'wb') as fh:
        fh.write(buf.getvalue())


def _fix_xml(xml: str, sheet_name: str | None) -> str:
    grades = _SHEET_GRADES.get(sheet_name, []) if sheet_name else []

    def fix_ser(m):
        series_xml = m.group(0)

        # ── 1. Strip phantom 0-value pts from <c:val> numCache ────────────
        def fix_val(vm):
            cache = vm.group(0)
            all_pts = re.findall(r'<c:pt idx="(\d+)"><c:v>(.*?)</c:v></c:pt>', cache)
            def is_real(v):
                try: return float(v) != 0
                except ValueError: return False
            good = [(idx, v) for idx, v in all_pts if is_real(v)]
            result = re.sub(r'<c:ptCount val="\d+"/>',
                            f'<c:ptCount val="{len(good)}"/>', cache)
            result = re.sub(r'<c:pt idx="\d+"><c:v>.*?</c:v></c:pt>', '', result)
            ins = result.rfind('</c:numCache>')
            new_pts = ''.join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in good)
            return result[:ins] + new_pts + result[ins:]

        series_xml = re.sub(r'<c:val>.*?</c:val>', fix_val, series_xml, flags=re.DOTALL)

        # ── 2. Inject <c:dPt> blocks after <c:idx val="0"/> (series order) ─
        # dPt blocks must appear before <c:dLbls> or <c:cat> in the series XML.
        if grades:
            dpt_blocks = ''.join(
                _dpt_xml(i, GRADE_COLORS[g])
                for i, g in enumerate(grades)
                if g in GRADE_COLORS
            )
            # Insert after the series <c:idx> tag (first one = series index)
            # which is always followed by <c:order> then optionally <c:tx>
            # We inject before <c:dLbls> if present, else before <c:cat>
            for anchor in ('<c:dLbls>', '<c:cat>', '<c:val>'):
                if anchor in series_xml:
                    series_xml = series_xml.replace(anchor, dpt_blocks + anchor, 1)
                    break

        return series_xml

    return re.sub(r'<c:ser>.*?</c:ser>', fix_ser, xml, flags=re.DOTALL)


# ── Constants ───────────────────────────────────────────────────────────────
GRADES      = ['A*', 'A', 'B', 'C']   # kept for Overview dropdown only

OV_ROWS     = 200   # how far Overview FILTER scans (rows 2 to OV_ROWS)
EXTRA       = 20    # extra rows of IF helpers beyond current data (for auto-expand)
CHART_EXTRA = 0     # extra rows in chart range — keeps chart tight
BLANK_ROWS  = 50    # blank input rows added below data on Overview


# ── Builder ─────────────────────────────────────────────────────────────────
def build(path, data_dict, dummy=None):
    if dummy is None:
        dummy = {}
    _SHEET_GRADES.clear()   # reset for this file
    workbook = xlsxwriter.Workbook(path)

    # ── Formats ──────────────────────────────────────────────────────────
    def make_fmt(**kw):
        base = {'font_name': 'Arial', 'font_size': 10, 'align': 'center',
                'valign': 'vcenter', 'border': 1, 'bg_color': '#FFFFFF'}
        base.update(kw)
        return workbook.add_format(base)

    fmt_paper_header    = make_fmt(bold=True, font_color='white', bg_color='#2E4057')
    fmt_overview_header = make_fmt(bold=True, font_color='white', bg_color='#1A3550')
    fmt_date            = make_fmt(num_format='dd-mmm-yyyy')
    fmt_date_alt        = make_fmt(num_format='dd-mmm-yyyy', bg_color='#EAF0FB')
    fmt_pct             = make_fmt(num_format='0%')
    fmt_pct_alt         = make_fmt(num_format='0%',        bg_color='#EAF0FB')
    fmt_pct_blank       = make_fmt(num_format='0%;-0%;')
    fmt_pct_blank_alt   = make_fmt(num_format='0%;-0%;', bg_color='#EAF0FB')
    fmt_plain           = workbook.add_format({'font_name': 'Arial', 'font_size': 10})

    def row_fmt(row_idx, kind):
        is_alt_row = row_idx % 2 == 0
        if kind == 'date':  return fmt_date_alt      if is_alt_row else fmt_date
        if kind == 'pct':   return fmt_pct_alt       if is_alt_row else fmt_pct
        if kind == 'pctz':  return fmt_pct_blank_alt if is_alt_row else fmt_pct_blank
        return make_fmt(bg_color='#EAF0FB') if is_alt_row else make_fmt()

    # Merge real + dummy data for Overview
    # Tuple format: (attempt_date, paper_name, score, max_score, grade, exam_year)
    all_real  = [(attempt_date, paper_name, score, max_score, grade, exam_year)
                 for paper_name, rows in data_dict.items()
                 for attempt_date, score, max_score, grade, exam_year in rows]
    all_dummy = [(attempt_date, paper_name, score, max_score, grade, exam_year)
                 for paper_name, rows in dummy.items()
                 for attempt_date, score, max_score, grade, exam_year in rows]
    all_overview_rows = sorted(all_real + all_dummy, key=lambda entry: entry[0])
    n_overview        = len(all_overview_rows)

    # ── OVERVIEW SHEET ───────────────────────────────────────────────────
    ws_overview = workbook.add_worksheet('Overview')
    ws_overview.set_column(0, 0, 16)   # A Date
    ws_overview.set_column(1, 1, 24)   # B Paper
    ws_overview.set_column(2, 2, 10)   # C Score
    ws_overview.set_column(3, 3, 12)   # D Max Score
    ws_overview.set_column(4, 4, 15)   # E Percentage (%)
    ws_overview.set_column(5, 5, 10)   # F Grade
    ws_overview.set_column(6, 6, 10)   # G Year
    ws_overview.set_column(7, 7,  0)   # H _Label — hidden
    ws_overview.set_row(0, 22)
    ws_overview.freeze_panes(1, 0)

    overview_headers = ['Date', 'Paper', 'Score', 'Max Score', 'Percentage (%)', 'Grade', 'Year', '_Label']
    for col_idx, header_text in enumerate(overview_headers):
        ws_overview.write(0, col_idx, header_text, fmt_overview_header)

    ws_overview.write_comment(
        'B1',
        'HOW TO ADD DATA:\n'
        '1. Enter Date in col A\n'
        '2. Select Paper from dropdown\n'
        '3. Enter Score in C, Max Score in D\n'
        '4. Percentage auto-calculates\n'
        '5. Select Grade from dropdown\n'
        '6. Enter exam Year in col G\n\n'
        'All sub-sheets update automatically.',
        {'x_scale': 2.5, 'y_scale': 3}
    )

    for row_offset, (attempt_date, paper_name, score, max_score, grade, exam_year) in enumerate(all_overview_rows):
        row_idx   = row_offset + 1
        excel_row = row_idx + 1
        ws_overview.write_datetime(row_idx, 0, attempt_date, row_fmt(row_idx, 'date'))
        ws_overview.write_string  (row_idx, 1, paper_name,   row_fmt(row_idx, 'cell'))
        ws_overview.write_number  (row_idx, 2, score,        row_fmt(row_idx, 'cell'))
        ws_overview.write_number  (row_idx, 3, max_score,    row_fmt(row_idx, 'cell'))
        ws_overview.write_formula (row_idx, 4,
                                   f'=IF(C{excel_row}="","",ROUND(C{excel_row}/D{excel_row},2))',
                                   row_fmt(row_idx, 'pct'), round(score / max_score, 2))
        ws_overview.write_string  (row_idx, 5, grade,        row_fmt(row_idx, 'cell'))
        ws_overview.write_number  (row_idx, 6, exam_year,    row_fmt(row_idx, 'cell'))
        ws_overview.write_formula (row_idx, 7,
                                   f'=IF(E{excel_row}="","",TEXT(E{excel_row},"0%")&" | "&F{excel_row})',
                                   fmt_plain, f'{round(score/max_score*100)}% | {grade}')

    # Blank rows for future data entry
    for row_offset in range(BLANK_ROWS):
        row_idx    = n_overview + 1 + row_offset
        excel_row  = row_idx + 1
        is_alt_row = row_idx % 2 == 0
        ws_overview.write_blank  (row_idx, 0, None, row_fmt(row_idx, 'date'))
        ws_overview.write_blank  (row_idx, 1, None, row_fmt(row_idx, 'cell'))
        ws_overview.write_blank  (row_idx, 2, None, row_fmt(row_idx, 'cell'))
        ws_overview.write_blank  (row_idx, 3, None, row_fmt(row_idx, 'cell'))
        ws_overview.write_formula(row_idx, 4,
                                  f'=IF(C{excel_row}="","",ROUND(C{excel_row}/D{excel_row},2))',
                                  fmt_pct_blank_alt if is_alt_row else fmt_pct_blank)
        ws_overview.write_blank  (row_idx, 5, None, row_fmt(row_idx, 'cell'))
        ws_overview.write_blank  (row_idx, 6, None, row_fmt(row_idx, 'cell'))
        ws_overview.write_formula(row_idx, 7,
                                  f'=IF(E{excel_row}="","",TEXT(E{excel_row},"0%")&" | "&F{excel_row})',
                                  fmt_plain, '')

    # Dropdowns on Overview
    ws_overview.data_validation(
        f'B2:B{n_overview + BLANK_ROWS + 1}',
        {'validate': 'list', 'source': list(data_dict.keys())}
    )
    ws_overview.data_validation(
        f'F2:F{n_overview + BLANK_ROWS + 1}',
        {'validate': 'list', 'source': GRADES}
    )

    # ── PAPER SUBSHEETS ──────────────────────────────────────────────────
    for sheet_name, rows in data_dict.items():
        # Combine real + dummy rows for this paper, sort by date
        all_rows  = sorted(rows + dummy.get(sheet_name, []), key=lambda entry: entry[0])
        n_entries = len(all_rows)
        # Register date-sorted grades for dPt colour injection
        _SHEET_GRADES[sheet_name] = [grade for _, _, _, grade, _ in all_rows]

        # FILTER condition referencing Overview col B (paper name)
        filter_cond = f'Overview!$B$2:$B${OV_ROWS}="{sheet_name}"'

        ws_paper = workbook.add_worksheet(sheet_name)

        # Column widths + default number formats applied to ALL cells in the column
        # (including FILTER spill results that can't be written individually).
        # No conditional formatting — keeps background white and preserves grade key colours.
        fmt_col_date = make_fmt(num_format='dd-mm-yy')
        fmt_col_pct  = make_fmt(num_format='0%')
        fmt_col_cell = make_fmt()

        ws_paper.set_column(0, 0, 14, fmt_col_date)  # A Date
        ws_paper.set_column(1, 1, 10, fmt_col_cell)  # B Score
        ws_paper.set_column(2, 2, 12, fmt_col_cell)  # C Max Score
        ws_paper.set_column(3, 3, 14, fmt_col_pct)   # D Percentage (%)
        ws_paper.set_column(4, 4,  8, fmt_col_cell)  # E Grade
        ws_paper.set_column(5, 5, 10, fmt_col_cell)  # F Year
        ws_paper.set_row(0, 22)
        ws_paper.freeze_panes(1, 0)

        # Headers
        paper_headers = ['Date', 'Score', 'Max Score', 'Percentage (%)', 'Grade', 'Year']
        for col_idx, header_text in enumerate(paper_headers):
            ws_paper.write(0, col_idx, header_text, fmt_paper_header)

        # ── Single CHOOSE+FILTER+SORT formula anchored at A2 ─────────────
        # One formula spills ALL 6 columns together, keeping rows perfectly aligned.
        # Separate per-column FILTERs each sort independently -> grades/scores mismatch.
        # CHOOSE({1,2,3,4,5,6}, Date, Score, MaxScore, Pct, Grade, Year) keeps rows locked.
        # Sort col 1 = Date ascending. Result spills across A2:F{n}.
        # Col A returns date serial numbers; set_column fmt_col_date shows dd-mm-yy.
        first_date, first_score, first_max, first_grade, first_year = all_rows[0]
        first_pct = round(first_score / first_max, 2)

        # Anchor 1 — col A: text dates as strings (dd-mm-yy).
        # TEXT() produces string output → chart uses strRef → text axis shows only
        # the exact dates that have data, not a continuous date range.
        # cell_format=None so the date format is NOT bleed onto spill-target cells.
        date_formula = (
            f'=IFERROR(TEXT(SORT(FILTER('
            f'Overview!$A$2:$A${OV_ROWS},'
            f'Overview!$B$2:$B${OV_ROWS}="{sheet_name}"'
            f'),1,1),"dd-mm-yy"),"")'
        )
        ws_paper.write_dynamic_array_formula(
            1, 0, 1, 0,
            date_formula,
            None,                              # no format → column default applies
            first_date.strftime('%d-%m-%y')    # cached string for numCache
        )

        # Anchor 2 — cols B-F: Score, MaxScore, Pct, Grade, Year.
        # CHOOSE({1..6}, Date, Score, MaxScore, Pct, Grade, Year) includes date as col 1
        # so SORT sorts by date (col 1, ascending). CHOOSECOLS then drops col 1,
        # returning cols 2-6 (Score, MaxScore, Pct, Grade, Year) in date-sorted order.
        # This guarantees B-F stay aligned with the A-col date spill.
        data_formula = (
            f'=IFERROR(CHOOSECOLS(SORT(FILTER('
            f'CHOOSE({{1,2,3,4,5,6}},'
            f'Overview!$A$2:$A${OV_ROWS},'   # col 1 → Date (sort key)
            f'Overview!$C$2:$C${OV_ROWS},'   # col 2 → Score
            f'Overview!$D$2:$D${OV_ROWS},'   # col 3 → Max Score
            f'Overview!$E$2:$E${OV_ROWS},'   # col 4 → Percentage
            f'Overview!$F$2:$F${OV_ROWS},'   # col 5 → Grade
            f'Overview!$G$2:$G${OV_ROWS}),'  # col 6 → Year
            f'Overview!$B$2:$B${OV_ROWS}="{sheet_name}")'
            f',1,1),2,3,4,5,6),"")'
        )
        ws_paper.write_dynamic_array_formula(
            1, 1, 1, 5,
            data_formula,
            None,           # no format → each column's set_column default applies
            first_score     # cached value for B2 (Score)
        )

        # ── Hidden col G: combined label "Pct Grade Year" for chart data labels ─
        # e.g. "63% B 2024". FILTER spills D, E, F; this formula concatenates them.
        # Written for rows 1..n_entries+EXTRA so labels auto-appear for new entries.
        ws_paper.set_column(6, 6, 0)   # G — hidden (width=0)
        fmt_label_hidden = workbook.add_format({'num_format': '@'})
        for row_offset in range(n_entries + EXTRA):
            row_idx   = row_offset + 1
            excel_row = row_idx + 1
            if row_offset < n_entries:
                _, score, max_score, grade, year = all_rows[row_offset]
                cached_label = f'{round(score/max_score*100):.0f}% {grade} {year}'
            else:
                cached_label = ''
            ws_paper.write_formula(
                row_idx, 6,
                f'=IF(D{excel_row}="","",TEXT(D{excel_row},"0%")&" "&E{excel_row}&" "&F{excel_row})',
                fmt_label_hidden, cached_label
            )

        # ── Chart — placed to the RIGHT of data starting at row 1 ────────
        # Col A (0): text dates     → x-axis categories (text axis, data-only ticks)
        # Col D (3): percentages    → single line-with-markers series with data labels
        #
        # chart_last_row uses CHART_EXTRA (small) to keep chart tight.
        # IF helper formulas still cover n_entries+EXTRA rows for full auto-expand.
        # patch_chart_phantoms strips 0/string phantom pts from all series numCache
        # so the line doesn't extend into the empty CHART_EXTRA region.
        chart_first_row = 1
        chart_last_row  = n_entries + CHART_EXTRA

        chart = workbook.add_chart({'type': 'line'})
        chart.show_blanks_as('gap')

        # Single line-with-markers series. Data labels come from hidden col G
        # which contains "Pct Grade" strings (e.g. "72% A"). xlsxwriter supports
        # custom label ranges via the 'custom' key in data_labels.
        chart.add_series({
            'name':       sheet_name,
            'categories': [sheet_name, chart_first_row, 0, chart_last_row, 0],
            'values':     [sheet_name, chart_first_row, 3, chart_last_row, 3],
            'line':   {'color': '#000000', 'width': 1.5},
            'marker': {
                'type':   'circle',
                'size':   7,
                'fill':   {'color': '#000000'},
                'border': {'color': '#000000'},
            },
            'data_labels': {
                'value':    False,
                'custom':   [{'formula': f"'{sheet_name}'!$G${row_offset+2}",
                              'delete':  False}
                             for row_offset in range(n_entries + CHART_EXTRA)],
                'position': 'above',
                'font':     {'bold': True, 'size': 8},
            },
        })

        chart.set_y_axis({
            'name':       'Score (%)',
            'min':        0,
            'max':        1,
            'major_unit': 0.1,
            'num_format': '0%',
        })
        chart.set_x_axis({
            'name':       'Date',
            'text_axis':  True,
            'num_font':   {'rotation': -45},
        })
        chart.set_title({'name': f'{sheet_name}'})
        chart.set_legend({'none': True})
        chart.set_size({'width': 520, 'height': 360})
        ws_paper.insert_chart(1, 7, chart)   # row 2, col H — right of data

        # ── Colour legend — horizontal Grade Key below data ──────────────
        # "Grade Key:" label in col A, then one coloured cell per grade in B-E.
        legend_row = 21   # row 22 — just below chart (chart occupies rows 2-21 at 360px)
        fmt_key_label = workbook.add_format({
            'font_name': 'Arial', 'font_size': 10, 'bold': True,
            'align': 'left', 'valign': 'vcenter',
        })
        ws_paper.write(legend_row, 7, 'Grade Key:', fmt_key_label)
        for col_offset, (grade, hex_col, font_col) in enumerate([
            ('A*', '1F6FEB', '#FFFFFF'),
            ('A',  '2DA44E', '#FFFFFF'),
            ('B',  'F1D084', '#000000'),
            ('C',  'D93F0B', '#FFFFFF'),
        ]):
            fmt_grade_cell = workbook.add_format({
                'font_name': 'Arial', 'font_size': 10, 'bold': True,
                'font_color': font_col,
                'bg_color':   f'#{hex_col}',
                'align': 'center', 'valign': 'vcenter',
                'border': 1, 'border_color': '#888888',
            })
            ws_paper.write(legend_row, 8 + col_offset, grade, fmt_grade_cell)

    workbook.close()
    patch_chart_phantoms(path)
    print(f'Saved + patched: {path}')

OUT_DIR = r'C:\Users\wuson\Desktop'
os.makedirs(OUT_DIR, exist_ok=True)

build(os.path.join(OUT_DIR, 'TEMPLATE_Results.xlsx'), subject_data)
print('Done.')
