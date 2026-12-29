EXAM RESULT TRACKER TEMPLATE
============================

WHAT THIS IS
------------
A Python script that builds an Excel workbook for tracking exam / past-paper
results for one subject. For each paper you get:

  * An "Overview" sheet: one master list where you type every attempt.
  * One sheet per paper: a date-sorted table plus a line chart of your
    percentage over time.

Chart features
  * One black line with a coloured dot per attempt, coloured by grade:
        A* = blue    A = green    B = yellow    C = red
  * Each dot is labelled "percentage grade year", e.g. "72% A 2022".
  * A "Grade Key" colour strip sits under each chart (row 22, columns H-L).
  * The x-axis shows only the dates you actually sat papers (no empty gaps).

The workbook is built from dummy data. Replace it with your own (see below).


REQUIREMENTS
------------
  * Python 3.9 or newer (3.10+ recommended)
  * xlsxwriter        ->  python -m pip install xlsxwriter
  * Microsoft Excel 365 / Excel 2021+ to OPEN the result. The sheets use
    dynamic-array formulas (FILTER, SORT, CHOOSECOLS) that older Excel
    versions and some other spreadsheet programs do not support.


HOW TO RUN
----------
  1. Install Python and xlsxwriter (see above).
  2. Open build_trackers_template.py and set OUT_DIR near the bottom to the
     folder where you want the .xlsx saved, e.g.
         OUT_DIR = r'C:\Users\you\Documents'
  3. Run:
         python build_trackers_template.py
  4. Close the workbook in Excel BEFORE re-running, otherwise you get
     "PermissionError: Permission denied".
  5. Open TEMPLATE_Results.xlsx in the output folder.


ADDING NEW RESULTS
------------------
Option A - inside Excel (no code needed, easiest day to day)
  1. Go to the Overview sheet.
  2. Fill the next blank row:
        Date | Paper (dropdown) | Score | Max Score | (Percentage auto) |
        Grade (dropdown) | Year
  3. The paper sheet and its chart update automatically.
  There are 50 blank, pre-formatted rows below your data (BLANK_ROWS).
  The Overview formulas read down to row 200 (OV_ROWS).

Option B - in the script (use this when rebuilding the file)
  Edit the data block near the top of build_trackers_template.py. Each row is
        (date(YYYY, M, D), score, max_score, 'GRADE', exam_year)
  for example
        (date(2026, 1, 5), 58, 100, 'C', 2020),
  Valid grades: 'A*', 'A', 'B', 'C'. Rows can be in any order; they are
  sorted by date. Then re-run the script.


ADDING, RENAMING OR REMOVING PAPERS (SUBSHEETS)
-----------------------------------------------
Papers are the keys of the data dictionary (subject_data):

    subject_data = {
        'Paper 1':  [ ...rows... ],
        'Paper 2':  [ ...rows... ],
        'Paper 3':  [ ...rows... ],
        'Combined': [ ...rows... ],
    }

  * ADD a paper: add a new key with at least ONE row, e.g.
        'Applied': [(date(2026, 2, 1), 70, 100, 'A', 2023)],
    A sheet and a chart are created for it, and it appears in the Overview
    Paper dropdown. Sheets appear in the order the keys are listed.
  * RENAME a paper: change the key. Keep names to 31 characters or fewer
    and avoid  / \ ? * [ ] :   (Excel sheet-name limits).
  * REMOVE a paper: delete its key and rows.
  * Every paper needs at least one row or the build will fail. If you want an
    empty paper, add one placeholder row with score 0 and an empty grade '':
        (date(2026, 7, 9), 0, 100, '', 2020),
    A score of 0 is not plotted on the chart.

  Max score does not have to be 100 (e.g. 70, 270, 300). Percentage is
  score / max score.


BUILDING SEVERAL WORKBOOKS (e.g. one per subject)
-------------------------------------------------
Make another data dictionary (physics_data = {...}, maths_data = {...}) and
add a build() call for each at the bottom:

    build(os.path.join(OUT_DIR, 'Physics_Results.xlsx'), physics_data)
    build(os.path.join(OUT_DIR, 'Maths_Results.xlsx'),   maths_data)


SETTINGS (constants near the top of the code)
---------------------------------------------
  OV_ROWS      200  How many Overview rows the paper sheets read.
  EXTRA         20  Spare label-formula rows below the data so new entries
                    get chart labels automatically.
  CHART_EXTRA    0  Extra rows included in the chart range. 0 = chart ends at
                    the last row in the script's data. Set to e.g. 10 if you
                    add results in Excel and want the chart to include them
                    without re-running the script.
  BLANK_ROWS    50  Blank input rows added under the Overview data.
  GRADES            Grades offered in the Overview dropdown.
  GRADE_COLORS      Hex colour for each grade's dot on the chart.
  OUT_DIR           Folder the workbook is saved to.


CHANGING GRADE COLOURS
----------------------
Edit GRADE_COLORS (chart dots). The Grade Key strip uses a separate list in
the "Colour legend" section of build(); change the hex values there too so
the key matches. Use hex WITHOUT '#' in GRADE_COLORS (e.g. '1F6FEB').

ADDING A NEW GRADE (e.g. 'D')
-----------------------------
  1. Add it to GRADES.
  2. Add a colour to GRADE_COLORS.
  3. Add a matching entry in the Grade Key list (and widen the key by one
     cell if you want it shown).


HOW IT WORKS (for the curious)
------------------------------
  * Overview holds the raw data. Each paper sheet pulls its rows with one
    dynamic-array formula (FILTER + SORT, then CHOOSECOLS) so score, grade
    and year always stay aligned with their date.
  * Dates are converted to text so the chart axis shows only real attempts.
  * xlsxwriter cannot colour individual chart points, so after saving, the
    script edits the chart XML and injects a <c:dPt> block per point with
    the grade colour. It also strips zero-value points so the line does not
    run off into empty rows.
  * The coloured dots are fixed at build time from the grades in the script.
    If you change a grade in Excel afterwards, the dot colour will NOT change
    until you re-run the script. The label text updates, the colour does not.


TROUBLESHOOTING
---------------
  * "No module named xlsxwriter"  -> python -m pip install xlsxwriter
    (use the same Python that runs the script).
  * "Permission denied" on the .xlsx -> close it in Excel and re-run.
  * Paper sheets blank / #NAME? -> your Excel does not support FILTER/SORT/
    CHOOSECOLS. Use Excel 365 or 2021+.
  * Dot colours wrong after editing grades in Excel -> re-run the script
    (see "How it works").
  * Build fails with an index error -> a paper has no rows. Add one row.
