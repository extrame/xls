# xls

[![GoDoc](https://godoc.org/github.com/extrame/xls?status.svg)](https://godoc.org/github.com/extrame/xls)
[![Ko-fi](https://img.shields.io/badge/Ko--fi-Support%20me-ff5e5b?logo=ko-fi&logoColor=white)](https://ko-fi.com/extrame)

Pure Golang xls library writen by [Rongshu Tech (chinese)](http://www.rongshu.tech), based on libxls. 

Thanks for contributions from Tamás Gulácsi @tgulacsi, @flyin9.

# Maintenance status

A change in my job meant I no longer worked with spreadsheet files as often as before, which made maintaining this library difficult. The library is maintained again: a round of fixes for the long-standing issues and pull requests of this repository has landed, cell values are rendered with the number format the file stores, and a workbook can be written as well as read. New reports are looked at, so please open an issue with the file that fails when you hit a problem.

# Known limitations

* This package reads BIFF5, BIFF7 and BIFF8 `.xls` files only. `.xlsx` (OOXML) and `.doc` (the Word binary format) are different formats and are not supported: a `.doc` file uses the same OLE2 container, but its document stream needs a parser of its own.
* Built-in number format ids 27-36 and 50-58 are locale dependent date and time formats. A BIFF file stores only the id, not the pattern, so the pattern is decided by the regional settings of the application that wrote the file. These cells are rendered as a neutral `yyyy/m/d` date instead of a region specific one. Per-cell formats (ids 164 and above) are rendered exactly.
* Text encoding of BIFF5 and BIFF7 workbooks is taken from the CODEPAGE record of the file. The charset argument of **Open** is only used when that record is missing or names an unknown codepage, and Windows-1251 remains the fallback. BIFF8 files mark every string as UTF-16 or Latin-1, so they need no charset.
* The BIFF8 specification allows 256 columns per sheet, and Excel stays inside that limit, but writers outside the specification do produce wider rows. Columns are counted in a 16 bit field, so a wider row reads back as a whole. `Row.LastCol` returns the column bound stored in the file, and writers disagree on whether that bound is the last column index or the column count, so scan with `for i := row.FirstCol(); i <= row.LastCol(); i++`.
* A worksheet is read into memory as a whole the first time it is accessed, so the heap grows with the amount of data on that sheet rather than with the number of rows actually read. Each sheet is parsed once, and the shared string table is decoded at **Open** and reused by every cell that refers to it. Read one sheet at a time and let the others stay unparsed when a workbook is very large.

# Formulas and hyperlinks

**Row.Col** never returns the text of a formula. A `FORMULA` record holds the value Excel last computed for the cell next to the tokens of the formula, and that value is what the library returns: a number rendered with the number format of the cell, `TRUE` or `FALSE`, an error such as `#DIV/0!`, or the text of a formula that computed a string. Nothing is evaluated and the tokens stay in `FormulaCol.Bts` untranslated.

A hyperlink stays apart from the value of its cell: the text a linked cell shows remains the cell value, and **WorkSheet.Hyperlink** returns the target behind it, so a caller can read both.

The parts of this area that are not implemented yet:

* The text of a formula. Turning `FormulaCol.Bts` into `=SUM(A1:A9)` needs a table of the token opcodes, and nothing reads it today.
* External references. The records that name another workbook or sheet (`EXTERNSHEET`, `SUPBOOK`) are not read, so the target of a formula that points outside the workbook is unknown and only the value the file stores is returned.
* Evaluation. A workbook is read as the file stores it; a caller that changes a cell has to recompute the cells that depend on it.
* Merging is reported but not expanded. `WorkSheet.MergedCells` returns the ranges of the cells a sheet merges and `WorkSheet.MergedRange` returns the range that covers one cell, but only the first cell of a range carries a value in the file: the cells the range covers other than that one still read as blank.
* Hyperlinks whose target is a moniker of a kind other than a URL or a file path. Such a record is read as a link without a target.
* The string result of a formula is taken from the `STRING` record that directly follows the `FORMULA` record; a writer that places another record in between makes that cell read as empty.

# Basic Usage

* Use **Open** function for open file
* Use **OpenWithCloser** function for open file and use the return value closer for close file
* Use **OpenReader** function for open xls from a reader, you should close related file in your own code
* **Row** never returns nil, and reading a column the row does not hold yields an empty string. A row the sheet does not hold and a row record that carries no cells both report `Row.IsEmpty`, which is how a loop skips blank rows; `WorkSheet.HasRow` tells the two cases apart.
* A linked cell keeps its own text: `Row.Col` returns what the cell shows, and `WorkSheet.Hyperlink(row, col)` returns the `HyperLink` record behind it (target URL, file path, text mark) or nil when the cell carries no link.
* `WorkSheet.MergedCells()` returns every range of merged cells, `WorkSheet.MergedRange(row, col)` the range that covers one cell and whether the sheet merges it:

```go
for _, r := range sheet.MergedCells() {
	fmt.Printf("%d:%d-%d:%d\n", r.FirstRow(), r.FirstCol(), r.LastRow(), r.LastCol())
}
if r, ok := sheet.MergedRange(3, 1); ok {
	// The value of the range is in its first cell.
	fmt.Println(sheet.Row(int(r.FirstRow())).Col(int(r.FirstCol())))
}
```

* Follow the example in GoDoc

# Command line: xls2csv

`cmd/xls2csv` exports the sheets of an `.xls` workbook as CSV:

```sh
go install github.com/extrame/xls/cmd/xls2csv@latest

# Every sheet becomes <workbook>_<sheet>.csv next to the input file
xls2csv book.xls

# List the sheets, then write one sheet to standard output
xls2csv -list book.xls
xls2csv -sheet 0 -out - book.xls

# A named sheet to a directory, with a BOM so Excel opens the file directly
xls2csv -sheet 汇总 -out out/ -bom book.xls

# GBK output for a tool chain that expects it, without empty rows
xls2csv -encoding gbk -skip-empty-rows -out gbk/ book.xls
```

| Option | Meaning |
| --- | --- |
| `-sheet name\|index` | Export one sheet, by exact name or zero based index; an exact name wins. Default: every sheet. |
| `-out path` | Output directory; a `.csv` file for a single sheet; `-` for standard output. Default: the directory of the input file. |
| `-encoding utf-8\|gbk` | Output encoding. `gb18030` is accepted too. Default `utf-8`. |
| `-bom` | Prefix UTF-8 output with a BOM so Excel detects the encoding. UTF-8 only. |
| `-skip-empty-rows` | Drop rows whose cells are all empty. |
| `-charset name` | Charset of BIFF5/BIFF7 text that carries no CODEPAGE record, for example `gbk`. |
| `-list` | Print the sheet names with their index and exit. |
| `-q` | Do not report each written file. |

The rules the output follows:

* A field is quoted when it holds a comma, a double quote, a carriage return or a line feed, and inner quotes are doubled. A single empty field is written as `""`, because an empty line would read back as no record at all.
* Rows run from the first to the last row record of the sheet. An empty row is written as empty fields so that row numbers match the sheet, unless `-skip-empty-rows` is given.
* A sheet without cells still produces its file, with no rows in it; with `-bom` that file holds the BOM alone.
* Numbers and dates are rendered by the format engine of the library (`Row.Col`), so their text is the text the reader returns; the command does not format cells on its own.
* `-encoding gbk` writes a character GBK cannot hold as its substitute character instead of failing the whole export over one cell.
* A sheet is read and written on its own, and the CSV is streamed through a 64 KB buffer, so memory does not grow with the number of rows. The library keeps a parsed sheet in memory after it is read (see *Known limitations*), so reach for `-sheet` when even one sheet is too large.
* Exported files are named `<workbook>_<sheet>.csv`; characters a file system refuses become underscores.

`-list` and the name form of `-sheet` use `WorkBook.SheetNames`, which reads the names without parsing the sheets.

# Loading in a long running process

A process that reloads a workbook on a timer, such as a scheduled import, keeps
its heap flat as long as every run releases what it opened:

* Call **Close** on a workbook returned by **Open**; it hands the file back.
  **OpenReader** does not own the reader, so close that one in your own code.
* Do not keep the workbook, a sheet or a row in a package level cache between
  runs. A parsed sheet holds every row of that sheet and the workbook holds the
  shared string table, so a retained reference keeps that memory alive.
* Reset the slice that collects the results of a run instead of appending to a
  package level one forever.

Reading a 1.2 MB workbook with all of its rows, 300 times in a row and closing it
every time, keeps the heap at about 400 KB and leaves a single open file
descriptor, which is the descriptor of the file currently being read.

# Writing

**WriteTo** writes a workbook as a BIFF8 file. The same builder also accepts a
workbook that was opened from a file:

```go
wb := xls.NewWorkBook()
sheet, err := wb.AddSheet("Data")
if err != nil {
	return err
}
if err := sheet.SetString(0, 0, "name"); err != nil {
	return err
}
if err := sheet.SetNumber(0, 1, 1.5); err != nil {
	return err
}
f, err := os.Create("out.xls")
if err != nil {
	return err
}
if _, err := wb.WriteTo(f); err != nil {
	return err
}
```

Rows and columns are zero based, a sheet holds 65536 rows and 256 columns, and a
sheet name may not be empty, longer than 31 characters, carry one of `:/\?*[]`
or repeat another sheet name in a different case.

A workbook opened from a file is written back by value: a cell that holds a
number stays a number and every other cell is written as text. Styles, formulas
and hyperlinks are not carried over, because the reader keeps them in records
the writer does not rebuild.

All text of a workbook shares one table, so repeated strings are stored once. A
string that does not fit in one record, which is more than about 8 KB once
encoded, makes **WriteTo** fail rather than write a file a reader cannot open.