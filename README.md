# xls

[![GoDoc](https://godoc.org/github.com/extrame/xls?status.svg)](https://godoc.org/github.com/extrame/xls)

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

# Basic Usage

* Use **Open** function for open file
* Use **OpenWithCloser** function for open file and use the return value closer for close file
* Use **OpenReader** function for open xls from a reader, you should close related file in your own code
* **Row** never returns nil, and reading a column the row does not hold yields an empty string. A row the sheet does not hold and a row record that carries no cells both report `Row.IsEmpty`, which is how a loop skips blank rows; `WorkSheet.HasRow` tells the two cases apart.
* A linked cell keeps its own text: `Row.Col` returns what the cell shows, and `WorkSheet.Hyperlink(row, col)` returns the `HyperLink` record behind it (target URL, file path, text mark) or nil when the cell carries no link.

* Follow the example in GoDoc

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