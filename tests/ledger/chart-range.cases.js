// Ranges and what Excel 2016 (16.0.4266) makes of them as chart source data: for each, the cells as typed, the range
// given to Chart.SetSourceData, the PlotBy it chose and the SERIES formulas of the series it made, copied as Excel
// gave them (the test VM, 2026-12-18). A SERIES formula is =SERIES(name, categories, values, order).
// tests/ledger/chart-range.test.js holds the Chart Wizard to them; `node tools/office-probe/chart-range.mjs` asks
// Excel again and says where its answers differ from this file.
const ROWS = 1, COLS = 2;   // Excel's xlRows and xlColumns
const D1 = '2026-01-01', D2 = '2026-02-01', D3 = '2026-03-01', D4 = '2026-04-01';
const SALES = [['Item', 'Region', 'Units', 'Price', 'Sales'], ['Pens', 'North', 120, 1.5, 180], ['Paper', 'South', 80, 4.25, 340], ['Ink', 'North', 15, 22, 330], ['Clips', 'East', 300, 0.4, 120]];
const YEARS = (corner, a, b, c) => [[corner, 2024, 2025], [a, 10, 20], [b, 30, 40], [c, 50, 60]];
const SMALL = [['Item', 'Units', 'Sales'], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60]];
const ITEMS = [['Item', 'Sales'], ['Pens', 10], ['Paper', 30], ['Ink', 50]];
const GAP = [['Item', 'x', 'Region', 'Sales'], ['Pens', 1, 'North', 10], ['Paper', 2, 'South', 30], ['Ink', 3, 'East', 50]];
const S = (...parts) => `=SERIES(${parts.join(',')})`;
/* [what, cells as typed, the range, PlotBy, the SERIES formulas, chart type] */
const CASES = [
  ['two columns of text are both labels', SALES, 'A1:E5', COLS, [S('Sheet1!$C$1', 'Sheet1!$A$2:$B$5', 'Sheet1!$C$2:$C$5', 1), S('Sheet1!$D$1', 'Sheet1!$A$2:$B$5', 'Sheet1!$D$2:$D$5', 2), S('Sheet1!$E$1', 'Sheet1!$A$2:$B$5', 'Sheet1!$E$2:$E$5', 3)]],
  ['two areas: the items and the sales', SALES, 'A1:A5,E1:E5', COLS, [S('Sheet1!$E$1', 'Sheet1!$A$2:$A$5', 'Sheet1!$E$2:$E$5', 1)]],
  ['two areas: regions, units and sales', SALES, 'B1:C5,E1:E5', COLS, [S('Sheet1!$C$1', 'Sheet1!$B$2:$B$5', 'Sheet1!$C$2:$C$5', 1), S('Sheet1!$E$1', 'Sheet1!$B$2:$B$5', 'Sheet1!$E$2:$E$5', 2)]],
  ['headings that are numbers are data', YEARS('Item', 'Pens', 'Paper', 'Ink'), 'A1:C4', COLS, [S('', 'Sheet1!$A$1:$A$4', 'Sheet1!$B$1:$B$4', 1), S('', 'Sheet1!$A$1:$A$4', 'Sheet1!$C$1:$C$4', 2)]],
  ['unless the top-left cell is empty', YEARS('', 'Pens', 'Paper', 'Ink'), 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['all numbers under an empty top-left cell', YEARS('', 1, 2, 3), 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['all numbers', YEARS(7, 1, 2, 3), 'A1:C4', COLS, [S('', '', 'Sheet1!$A$1:$A$4', 1), S('', '', 'Sheet1!$B$1:$B$4', 2), S('', '', 'Sheet1!$C$1:$C$4', 3)]],
  ['a column of dates is the labels', [['Date', 'Sales'], [D1, 10], [D2, 30], [D3, 50]], 'A1:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1)]],
  ['text, then dates: two label columns', [['Name', 'Date', 'Sales'], ['a', D1, 10], ['b', D2, 30], ['c', D3, 50]], 'A1:C4', COLS, [S('Sheet1!$C$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$C$2:$C$4', 1)]],
  ['headings that are dates go on the axis: series in rows', [['Item', D1, D2], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60]], 'A1:C4', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$2:$C$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$3:$C$3', 2), S('Sheet1!$A$4', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$4:$C$4', 3)]],
  ['a column of text among the numbers: all before it are labels', [['Item', 'Units', 'Status', 'Sales'], ['Pens', 10, 'ok', 20], ['Paper', 30, 'late', 40], ['Ink', 50, 'ok', 60]], 'A1:D4', COLS, [S('Sheet1!$D$1', 'Sheet1!$A$2:$C$4', 'Sheet1!$D$2:$D$4', 1)]],
  ['years with gaps, then quarters', [['Year', 'Quarter', 'Sales', 'Cost'], [2025, 'Q1', 10, 5], ['', 'Q2', 30, 6], [2026, 'Q1', 50, 7], ['', 'Q2', 70, 8]], 'A1:D5', COLS, [S('Sheet1!$C$1', 'Sheet1!$A$2:$B$5', 'Sheet1!$C$2:$C$5', 1), S('Sheet1!$D$1', 'Sheet1!$A$2:$B$5', 'Sheet1!$D$2:$D$5', 2)]],
  ['more columns than rows: series in rows', [['Item', 'Q1', 'Q2', 'Q3', 'Q4', 'Q5'], ['Pens', 10, 20, 30, 40, 50], ['Paper', 30, 40, 50, 60, 70]], 'A1:F3', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$F$1', 'Sheet1!$B$2:$F$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$F$1', 'Sheet1!$B$3:$F$3', 2)]],
  ['series in rows named by two label columns', [['Item', 'Region', 'Q1', 'Q2', 'Q3', 'Q4', 'Q5'], ['Pens', 'North', 10, 20, 30, 40, 50], ['Paper', 'South', 30, 40, 50, 60, 70]], 'A1:G3', ROWS, [S('Sheet1!$A$2:$B$2', 'Sheet1!$C$1:$G$1', 'Sheet1!$C$2:$G$2', 1), S('Sheet1!$A$3:$B$3', 'Sheet1!$C$1:$G$1', 'Sheet1!$C$3:$G$3', 2)]],
  ['no heading row, two columns of text', [['Pens', 'North', 10], ['Paper', 'South', 30], ['Ink', 'East', 50]], 'A1:C3', COLS, [S('', 'Sheet1!$A$1:$B$3', 'Sheet1!$C$1:$C$3', 1)]],
  ['a total with no label in the last row: the items are no labels', [...ITEMS, ['', 90]], 'A1:B5', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$5', 1), S('Sheet1!$B$1', '', 'Sheet1!$B$2:$B$5', 2)]],

  ['text in a column, but not in its last row', [['Item', 'Note', 'Sales'], ['Pens', 'x', 10], ['Paper', '', 30], ['Ink', '', 50]], 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['an empty cell in the middle of the labels', [['Item', 'Sales'], ['Pens', 10], ['', 30], ['Ink', 50]], 'A1:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1)]],
  ['text only in the last row of a column', [['Item', 'Sales'], [1, 10], [2, 30], ['Ink', 50]], 'A1:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1)]],
  ['a number in the last row of a column of text', [['Item', 'Sales'], ['Pens', 10], ['Paper', 30], [3, 50]], 'A1:B4', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$4', 1), S('Sheet1!$B$1', '', 'Sheet1!$B$2:$B$4', 2)]],
  ['text in the middle of the last column: two heading rows', [['Item', 'Q1', 'Q2'], ['Pens', 10, 'n/a'], ['Paper', 30, 40]], 'A1:C3', ROWS, [S('Sheet1!$A$3', 'Sheet1!$B$1:$C$2', 'Sheet1!$B$3:$C$3', 1)]],
  ['text in the bottom right cell: one cell stays data', [['Item', 'Q1', 'Q2'], ['Pens', 10, 20], ['Paper', 30, 'n/a']], 'A1:C3', ROWS, [S('Sheet1!$A$3:$B$3', 'Sheet1!$C$1:$C$2', 'Sheet1!$C$3', 1)]],
  ['an empty top-left cell counts one heading row, whatever is below', [['', 2025, 2025], ['Item', 'H1', 'H2'], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60]], 'A1:C5', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$5', 'Sheet1!$B$2:$B$5', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$5', 'Sheet1!$C$2:$C$5', 2)]],
  ['date headings over six rows: still series in rows', [['Item', D1, D2], ['a', 10, 20], ['b', 30, 40], ['c', 50, 60], ['d', 70, 80], ['e', 90, 95], ['f', 11, 12]], 'A1:C7', ROWS, [2, 3, 4, 5, 6, 7].map((r, i) => S(`Sheet1!$A$${r}`, 'Sheet1!$B$1:$C$1', `Sheet1!$B$${r}:$C$${r}`, i + 1))],
  ['as many rows as columns: series in rows', [['Item', 'Region', 'Q1', 'Q2'], ['Pens', 'North', 1, 2], ['Paper', 'South', 3, 4]], 'A1:D3', ROWS, [S('Sheet1!$A$2:$B$2', 'Sheet1!$C$1:$D$1', 'Sheet1!$C$2:$D$2', 1), S('Sheet1!$A$3:$B$3', 'Sheet1!$C$1:$D$1', 'Sheet1!$C$3:$D$3', 2)]],
  ['three by three: series in rows', [['Item', 'A', 'B', 'C'], ['x', 1, 2, 3], ['y', 4, 5, 6], ['z', 7, 8, 9]], 'A1:D4', ROWS, [2, 3, 4].map((r, i) => S(`Sheet1!$A$${r}`, 'Sheet1!$B$1:$D$1', `Sheet1!$B$${r}:$D$${r}`, i + 1))],
  ['two rows of three', [['Item', 'A', 'B', 'C'], ['x', 1, 2, 3], ['y', 4, 5, 6]], 'A1:D3', ROWS, [2, 3].map((r, i) => S(`Sheet1!$A$${r}`, 'Sheet1!$B$1:$D$1', `Sheet1!$B$${r}:$D$${r}`, i + 1))],
  ['no heading over the last column: no heading row', [['Item', 'Units', ''], ['Pens', 10, 20], ['Paper', 30, 40]], 'A1:C3', COLS, [S('', 'Sheet1!$A$1:$A$3', 'Sheet1!$B$1:$B$3', 1), S('', 'Sheet1!$A$1:$A$3', 'Sheet1!$C$1:$C$3', 2)]],
  ['a total with its label is a category', [['Item', 'Units', 'Sales'], ['Pens', 10, 20], ['Paper', 30, 40], ['Total', 40, 60]], 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['an empty row, then a total', [...ITEMS, ['', ''], ['', 90]], 'A1:B6', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$6', 1), S('Sheet1!$B$1', '', 'Sheet1!$B$2:$B$6', 2)]],
  ['one column with a heading', [['Sales'], [10], [30], [50]], 'A1:A4', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$4', 1)]],
  ['one column of numbers', [[10], [30], [50]], 'A1:A3', COLS, [S('', '', 'Sheet1!$A$1:$A$3', 1)]],
  ['the numbers alone', ITEMS, 'B2:B3', COLS, [S('', '', 'Sheet1!$B$2:$B$3', 1)]],
  ['labels and numbers without their headings', ITEMS, 'A2:B3', COLS, [S('', 'Sheet1!$A$2:$A$3', 'Sheet1!$B$2:$B$3', 1)]],
  ['logical values are data', [['Item', 'Units', 'Sales'], ['Pens', 'TRUE', 20], ['Paper', 'FALSE', 40]], 'A1:C3', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$2:$C$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$3:$C$3', 2)]],
  ['errors are data', [['Item', 'Units', 'Sales'], ['Pens', '=NA()', 20], ['Paper', '=1/0', 40]], 'A1:C3', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$2:$C$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$3:$C$3', 2)]],
  ['times are labels as dates are', [['When', 'Sales'], ['6:00', 10], ['12:00', 30], ['18:00', 50]], 'A1:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1)]],
  ['percentages are data', [['Rate', 'Sales'], ['25%', 10], ['50%', 30], ['75%', 50]], 'A1:B4', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$4', 1), S('Sheet1!$B$1', '', 'Sheet1!$B$2:$B$4', 2)]],
  ['areas one under the other', ITEMS, 'A1:B1,A3:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$3:$A$4', 'Sheet1!$B$3:$B$4', 1)]],

  ['two empty cells at the top left: two label columns', [['', '', 'Sales'], ['Pens', 'North', 10], ['Paper', 'South', 30], ['Ink', 'East', 50]], 'A1:C4', COLS, [S('Sheet1!$C$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$C$2:$C$4', 1)]],
  ['two empty cells down the first column: two heading rows', [['', 'Q1', 'Q2'], ['', 'a', 'b'], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60]], 'A1:C5', COLS, [S('Sheet1!$B$1:$B$2', 'Sheet1!$A$3:$A$5', 'Sheet1!$B$3:$B$5', 1), S('Sheet1!$C$1:$C$2', 'Sheet1!$A$3:$A$5', 'Sheet1!$C$3:$C$5', 2)]],
  ['a column of dates beside more columns than rows: still series in columns', [['Date', 'A', 'B', 'C'], [D1, 1, 2, 3], [D2, 4, 5, 6]], 'A1:D3', COLS, ['B', 'C', 'D'].map((c, i) => S(`Sheet1!$${c}$1`, 'Sheet1!$A$2:$A$3', `Sheet1!$${c}$2:$${c}$3`, i + 1))],
  ['numbers, two rows of three', [[1, 2, 3], [4, 5, 6]], 'A1:C2', ROWS, [S('', '', 'Sheet1!$A$1:$C$1', 1), S('', '', 'Sheet1!$A$2:$C$2', 2)]],
  ['numbers, two by two', [[1, 2], [3, 4]], 'A1:B2', ROWS, [S('', '', 'Sheet1!$A$1:$B$1', 1), S('', '', 'Sheet1!$A$2:$B$2', 2)]],
  ['numbers, three rows of two', [[1, 2], [3, 4], [5, 6]], 'A1:B3', COLS, [S('', '', 'Sheet1!$A$1:$A$3', 1), S('', '', 'Sheet1!$B$1:$B$3', 2)]],
  ['two heading rows of text', [['Item', 'Yx', 'Yx'], ['Kind', 'H1', 'H2'], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60]], 'A1:C5', COLS, [S('Sheet1!$B$1:$B$2', 'Sheet1!$A$3:$A$5', 'Sheet1!$B$3:$B$5', 1), S('Sheet1!$C$1:$C$2', 'Sheet1!$A$3:$A$5', 'Sheet1!$C$3:$C$5', 2)]],
  ['one row with its label', [['Pens', 10, 20, 30]], 'A1:D1', ROWS, [S('Sheet1!$A$1', '', 'Sheet1!$B$1:$D$1', 1)]],
  ['an empty cell at the bottom right', [['Item', 'A', 'B'], ['x', 1, 2], ['y', 3, '']], 'A1:C3', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$2:$C$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$C$1', 'Sheet1!$B$3:$C$3', 2)]],
  ['no label in the last row, three columns', [['Item', 'A', 'B'], ['x', 1, 2], ['', 3, 4]], 'A1:C3', ROWS, [S('', 'Sheet1!$A$1:$C$1', 'Sheet1!$A$2:$C$2', 1), S('', 'Sheet1!$A$1:$C$1', 'Sheet1!$A$3:$C$3', 2)]],
  ['date headings, more columns than rows', [['Item', D1, D2, D3, D4], ['a', 10, 20, 30, 40], ['b', 30, 40, 50, 60]], 'A1:E3', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$E$1', 'Sheet1!$B$2:$E$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$E$1', 'Sheet1!$B$3:$E$3', 2)]],
  ['date headings and no label column', [[D1, D2], [10, 20], [30, 40], [50, 60]], 'A1:B4', ROWS, [2, 3, 4].map((r, i) => S('', 'Sheet1!$A$1:$B$1', `Sheet1!$A$${r}:$B$${r}`, i + 1))],
  ['date headings beside an empty top-left cell: the size decides', [['', D1, D2], ['a', 10, 20], ['b', 30, 40], ['c', 50, 60]], 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['dates both ways: the column of dates is the axis', [['Date', D1, D2], [D1, 10, 20], [D2, 30, 40], [D3, 50, 60]], 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],

  ['whole columns', SMALL, 'A:C', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['two whole columns', SMALL, 'A:A,C:C', COLS, [S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 1)]],
  ['an empty row under the table: no labels', SMALL, 'A1:C5', COLS, ['A', 'B', 'C'].map((c, i) => S(`Sheet1!$${c}$1`, '', `Sheet1!$${c}$2:$${c}$5`, i + 1))],
  ['two columns and an empty row under them', ITEMS, 'A1:B5', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$5', 1), S('Sheet1!$B$1', '', 'Sheet1!$B$2:$B$5', 2)]],
  ['a column of dates under an empty top-left cell: the size decides', [['', 'A', 'B', 'C'], [D1, 1, 2, 3], [D2, 4, 5, 6]], 'A1:D3', ROWS, [S('Sheet1!$A$2', 'Sheet1!$B$1:$D$1', 'Sheet1!$B$2:$D$2', 1), S('Sheet1!$A$3', 'Sheet1!$B$1:$D$1', 'Sheet1!$B$3:$D$3', 2)]],
  ['text and dates as label columns: the size decides', [['Name', 'Date', 'A', 'B', 'C'], ['a', D1, 1, 2, 3], ['b', D2, 4, 5, 6]], 'A1:E3', ROWS, [S('Sheet1!$A$2:$B$2', 'Sheet1!$C$1:$E$1', 'Sheet1!$C$2:$E$2', 1), S('Sheet1!$A$3:$B$3', 'Sheet1!$C$1:$E$1', 'Sheet1!$C$3:$E$3', 2)]],
  ['one empty cell at the top left, two columns of text: one label column', [['', 'Region', 'Sales'], ['Pens', 'North', 10], ['Paper', 'South', 30], ['Ink', 'East', 50]], 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)]],
  ['dates over text in the headings: series in rows', [['Item', D1, D2], ['Kind', 'H1', 'H2'], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60], ['x', 1, 2], ['y', 3, 4]], 'A1:C7', ROWS, [3, 4, 5, 6, 7].map((r, i) => S(`Sheet1!$A$${r}`, 'Sheet1!$B$1:$C$2', `Sheet1!$B$${r}:$C$${r}`, i + 1))],
  ['text over dates in the headings: the size decides', [['Item', 'Y', 'Y'], ['Kind', D1, D2], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60], ['x', 1, 2], ['y', 3, 4]], 'A1:C7', COLS, [S('Sheet1!$B$1:$B$2', 'Sheet1!$A$3:$A$7', 'Sheet1!$B$3:$B$7', 1), S('Sheet1!$C$1:$C$2', 'Sheet1!$A$3:$A$7', 'Sheet1!$C$3:$C$7', 2)]],
  ['date headings beside an empty top-left cell, four rows', [['', D1, D2], ['a', 10, 20], ['b', 30, 40], ['c', 50, 60], ['d', 70, 80]], 'A1:C5', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$5', 'Sheet1!$B$2:$B$5', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$5', 'Sheet1!$C$2:$C$5', 2)]],
  ['XY: two columns of numbers are X and Y', [[1, 10], [2, 30], [3, 50]], 'A1:B3', COLS, [S('', 'Sheet1!$A$1:$A$3', 'Sheet1!$B$1:$B$3', 1)], 'scatter'],
  ['XY: with headings', [['X', 'Y'], [1, 10], [2, 30], [3, 50]], 'A1:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1)], 'scatter'],
  ['XY: three by three goes by rows, the headings its X values', [['X', 'Y', 'Z'], [1, 10, 5], [2, 30, 6], [3, 50, 7]], 'A1:C4', ROWS, [2, 3, 4].map((r, i) => S('', 'Sheet1!$A$1:$C$1', `Sheet1!$A$${r}:$C$${r}`, i + 1)), 'scatter'],
  ['XY: labels first', [['Item', 'X', 'Y'], ['a', 1, 10], ['b', 2, 30], ['c', 3, 50]], 'A1:C4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1), S('Sheet1!$C$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$C$2:$C$4', 2)], 'scatter'],
  ['columns of numbers with headings, no XY: both are series', [['X', 'Y'], [1, 10], [2, 30], [3, 50]], 'A1:B4', COLS, [S('Sheet1!$A$1', '', 'Sheet1!$A$2:$A$4', 1), S('Sheet1!$B$1', '', 'Sheet1!$B$2:$B$4', 2)]],
  ['numbers entered as text are labels', [['Code', 'Sales'], ["'001", 10], ["'002", 30], ["'003", 50]], 'A1:B4', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4', 1)]],
  ['a formula\'s "" in the last row is text', [['Item', 'Sales'], ['Pens', 10], ['=""', '=SUM(B2:B2)']], 'A1:B3', COLS, [S('Sheet1!$B$1', 'Sheet1!$A$2:$A$3', 'Sheet1!$B$2:$B$3', 1)]],
  /* a multiple selection with a gap among its label columns or heading rows: Excel takes a block of the sheet from the
     first one on, the column or row in the gap with it; the series are the selected cells outside that block */
  ['label columns A and C: the labels are A and B', GAP, 'A1:A4,C1:D4', COLS, [S('Sheet1!$D$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$D$2:$D$4', 1)]],
  ['label columns A and C, two columns of data', [['Item', 'x', 'Region', 'Units', 'Sales'], ['Pens', 1, 'North', 10, 20], ['Paper', 2, 'South', 30, 40], ['Ink', 3, 'East', 50, 60]], 'A1:A4,C1:E4', COLS, [S('Sheet1!$D$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$D$2:$D$4', 1), S('Sheet1!$E$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$E$2:$E$4', 2)]],
  ['label columns B and D', [['n', 'Item', 'x', 'Region', 'Sales'], [0, 'Pens', 1, 'North', 10], [0, 'Paper', 2, 'South', 30], [0, 'Ink', 3, 'East', 50]], 'B1:B4,D1:E4', COLS, [S('Sheet1!$E$1', 'Sheet1!$B$2:$C$4', 'Sheet1!$E$2:$E$4', 1)]],
  ['label columns A and C, a row left out too', [...GAP.slice(0, 3), ['z', 9, 'zz', 9], GAP[3]], 'A1:A3,C1:D3,A5,C5:D5', COLS, [S('Sheet1!$D$1', '(Sheet1!$A$2:$B$3,Sheet1!$A$5:$B$5)', '(Sheet1!$D$2:$D$3,Sheet1!$D$5)', 1)]],
  ['series in rows named by label columns A and C: the row from C on is data', [['Item', 'x', 'Region', 'Q1', 'Q2', 'Q3', 'Q4'], ['Pens', 1, 'North', 10, 20, 30, 40], ['Paper', 2, 'South', 30, 40, 50, 60]], 'A1:A3,C1:G3', ROWS, [S('Sheet1!$A$2:$B$2', 'Sheet1!$C$1:$G$1', 'Sheet1!$C$2:$G$2', 1), S('Sheet1!$A$3:$B$3', 'Sheet1!$C$1:$G$1', 'Sheet1!$C$3:$G$3', 2)]],
  ['heading rows 1 and 3, series in rows: the headings are rows 1 and 2', [['Item', 'Q1', 'Q2', 'Q3', 'Q4', 'Q5'], ['x', 1, 2, 3, 4, 5], ['Half', 'H1', 'H1', 'H2', 'H2', 'H2'], ['Pens', 10, 20, 30, 40, 50]], 'A1:F1,A3:F4', ROWS, [S('Sheet1!$A$4', 'Sheet1!$B$1:$F$2', 'Sheet1!$B$4:$F$4', 1)]],
  ['heading rows 1 and 3, series in columns: row 3 is data', [['Item', 'Units', 'Sales'], ['x', 1, 2], ['Kind', 'a', 'b'], ['Pens', 10, 20], ['Paper', 30, 40], ['Ink', 50, 60]], 'A1:C1,A3:C6', COLS, [S('Sheet1!$B$1:$B$2', 'Sheet1!$A$3:$A$6', 'Sheet1!$B$3:$B$6', 1), S('Sheet1!$C$1:$C$2', 'Sheet1!$A$3:$A$6', 'Sheet1!$C$3:$C$6', 2)]],
  ['a label column, two data columns apart, a row left out', [['Item', 'x', 'Units', 'y', 'Sales'], ['Pens', 1, 10, 0, 20], ['Paper', 2, 30, 0, 40], ['z', 9, 9, 9, 9], ['Ink', 3, 50, 0, 60]], 'A1:A3,C1:C3,E1:E3,A5,C5,E5', COLS, [S('Sheet1!$C$1', '(Sheet1!$A$2:$A$3,Sheet1!$A$5)', '(Sheet1!$C$2:$C$3,Sheet1!$C$5)', 1), S('Sheet1!$E$1', '(Sheet1!$A$2:$A$3,Sheet1!$A$5)', '(Sheet1!$E$2:$E$3,Sheet1!$E$5)', 2)]],
  ['two label columns together, the data columns apart', [['Item', 'Region', 'x', 'Units', 'y', 'Sales'], ['Pens', 'North', 0, 10, 0, 20], ['Paper', 'South', 0, 30, 0, 40], ['Ink', 'East', 0, 50, 0, 60]], 'A1:B4,D1:D4,F1:F4', COLS, [S('Sheet1!$D$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$D$2:$D$4', 1), S('Sheet1!$F$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$F$2:$F$4', 2)]],
  /* an empty top-left cell counts the empty cells inside its own area only */
  ['an empty top-left cell in an area one column wide: one label column', [['', '', '', 'Sales', 'Cost'], ['Pens', 1, 'North', 10, 20], ['Paper', 2, 'South', 30, 40], ['Ink', 3, 'East', 50, 60]], 'A1:A4,C1:E4', ROWS, [2, 3, 4].map((r, i) => S(`Sheet1!$A$${r}`, 'Sheet1!$C$1:$E$1', `Sheet1!$C$${r}:$E$${r}`, i + 1))],
  ['an empty top-left cell in an area two columns wide: two, whatever the next area starts with', [['', '', 'x', '', 'Cost'], ['Pens', 'a', 1, 'North', 20], ['Paper', 'b', 2, 'South', 40], ['Ink', 'c', 3, 'East', 60]], 'A1:B4,D1:E4', COLS, [S('Sheet1!$D$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$D$2:$D$4', 1), S('Sheet1!$E$1', 'Sheet1!$A$2:$B$4', 'Sheet1!$E$2:$E$4', 2)]],
  ['an empty top-left cell in an area one row tall: one heading row', [['', 'Q1', 'Q2', 'Q3'], ['x', 1, 2, 3], ['', 'a', 'b', 'c'], ['Pens', 10, 20, 30], ['Paper', 30, 40, 50], ['Ink', 50, 60, 70], ['Pad', 1, 2, 3]], 'A1:D1,A3:D7', COLS, ['B', 'C', 'D'].map((c, i) => S(`Sheet1!$${c}$1`, 'Sheet1!$A$3:$A$7', `Sheet1!$${c}$3:$${c}$7`, i + 1))],
];

module.exports = { ROWS, COLS, CASES };
