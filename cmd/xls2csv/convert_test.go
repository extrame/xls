package main

import (
	"bytes"
	"encoding/binary"
	"encoding/csv"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"testing"

	"github.com/extrame/ole2"
	"github.com/extrame/xls"
	"golang.org/x/text/encoding/simplifiedchinese"
)

// testCell is one cell of a workbook built for a test.
type testCell struct {
	row, col int
	text     string
	number   float64
	isNumber bool
}

func text(row, col int, value string) testCell {
	return testCell{row: row, col: col, text: value}
}

func number(row, col int, value float64) testCell {
	return testCell{row: row, col: col, number: value, isNumber: true}
}

type testSheet struct {
	name  string
	cells []testCell
}

// writeXLS builds an .xls file with the given sheets, so the tests run against
// a real workbook instead of a mocked reader.
func writeXLS(t *testing.T, path string, sheets []testSheet) {
	t.Helper()
	wb := xls.NewWorkBook()
	for _, spec := range sheets {
		sheet, err := wb.AddSheet(spec.name)
		if err != nil {
			t.Fatalf("AddSheet(%q): %v", spec.name, err)
		}
		for _, cell := range spec.cells {
			if cell.isNumber {
				err = sheet.SetNumber(cell.row, cell.col, cell.number)
			} else {
				err = sheet.SetString(cell.row, cell.col, cell.text)
			}
			if err != nil {
				t.Fatalf("set %s at %d/%d: %v", spec.name, cell.row, cell.col, err)
			}
		}
	}
	file, err := os.Create(path)
	if err != nil {
		t.Fatalf("create %s: %v", path, err)
	}
	if _, err := wb.WriteTo(file); err != nil {
		file.Close()
		t.Fatalf("write %s: %v", path, err)
	}
	if err := file.Close(); err != nil {
		t.Fatalf("close %s: %v", path, err)
	}
}

func readFile(t *testing.T, path string) string {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatalf("read %s: %v", path, err)
	}
	return string(data)
}

// A record is quoted only when it holds a delimiter, a quote or a line break,
// an empty row keeps its place, and a one column blank cell is written as ""
// so it does not read back as a missing record.
func TestConvertAllSheetsAndEscaping(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{
		{name: "Data", cells: []testCell{
			text(0, 0, "name"), text(0, 1, "note"),
			text(1, 0, "a,b"), text(1, 1, `say "hi"`),
			text(2, 0, "line1\nline2"), text(2, 1, "plain"),
			text(3, 0, ""), text(3, 1, ""),
			text(5, 0, "end"), text(5, 1, "x"),
		}},
		{name: "One", cells: []testCell{
			text(0, 0, "v"),
			text(1, 0, ""),
		}},
	})

	out := filepath.Join(dir, "out")
	outputs, err := ConvertFile(input, Options{Out: out}, io.Discard, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if len(outputs) != 2 {
		t.Fatalf("wrote %d files, want 2: %+v", len(outputs), outputs)
	}
	if outputs[0].Sheet != "Data" || outputs[1].Sheet != "One" {
		t.Fatalf("sheets = %q, %q, want Data, One", outputs[0].Sheet, outputs[1].Sheet)
	}
	if outputs[0].Rows != 6 || outputs[0].Columns != 2 {
		t.Fatalf("Data = %d rows x %d columns, want 6 x 2", outputs[0].Rows, outputs[0].Columns)
	}

	wantData := "name,note\n" +
		"\"a,b\",\"say \"\"hi\"\"\"\n" +
		"\"line1\nline2\",plain\n" +
		",\n" +
		",\n" +
		"end,x\n"
	if got := readFile(t, filepath.Join(out, "book_Data.csv")); got != wantData {
		t.Errorf("book_Data.csv = %q, want %q", got, wantData)
	}
	wantOne := "v\n\"\"\n"
	if got := readFile(t, filepath.Join(out, "book_One.csv")); got != wantOne {
		t.Errorf("book_One.csv = %q, want %q", got, wantOne)
	}

	// The escaped file has to read back through a standard CSV reader with the
	// original values, including the newline inside a field.
	records, err := csv.NewReader(strings.NewReader(wantData)).ReadAll()
	if err != nil {
		t.Fatalf("parse the expected CSV: %v", err)
	}
	want := [][]string{
		{"name", "note"},
		{"a,b", `say "hi"`},
		{"line1\nline2", "plain"},
		{"", ""},
		{"", ""},
		{"end", "x"},
	}
	if !reflect.DeepEqual(records, want) {
		t.Errorf("CSV reads back as %q, want %q", records, want)
	}
}

// An all-empty row is kept by default so row numbers match the sheet, and
// -skip-empty-rows drops it. A cell holding 0 is not empty.
func TestSkipEmptyRows(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{{name: "Data", cells: []testCell{
		text(0, 0, "top"),
		number(1, 0, 0),
		text(3, 0, "bottom"),
	}}})

	var buf bytes.Buffer
	outputs, err := ConvertFile(input, Options{Sheet: "0", Out: "-"}, &buf, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if outputs[0].Rows != 4 {
		t.Fatalf("wrote %d rows, want 4", outputs[0].Rows)
	}
	if want := "top\n0\n\"\"\nbottom\n"; buf.String() != want {
		t.Errorf("CSV = %q, want %q", buf.String(), want)
	}

	buf.Reset()
	outputs, err = ConvertFile(input, Options{Sheet: "0", Out: "-", SkipEmptyRows: true}, &buf, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if outputs[0].Rows != 3 {
		t.Fatalf("wrote %d rows, want 3", outputs[0].Rows)
	}
	if want := "top\n0\nbottom\n"; buf.String() != want {
		t.Errorf("CSV = %q, want %q", buf.String(), want)
	}
}

// A sheet without cells still produces its file, with no rows in it.
func TestEmptySheet(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{
		{name: "Empty"},
		{name: "Data", cells: []testCell{text(0, 0, "x")}},
	})

	outputs, err := ConvertFile(input, Options{Out: dir}, io.Discard, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if len(outputs) != 2 || outputs[0].Rows != 0 || outputs[0].Columns != 0 {
		t.Fatalf("outputs = %+v, want an empty sheet first", outputs)
	}
	if got := readFile(t, filepath.Join(dir, "book_Empty.csv")); got != "" {
		t.Errorf("empty sheet CSV = %q, want no bytes", got)
	}

	var buf bytes.Buffer
	if _, err := ConvertFile(input, Options{Sheet: "Empty", Out: "-", BOM: true}, &buf, nil); err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if want := string(utf8BOM); buf.String() != want {
		t.Errorf("empty sheet with BOM = %q, want %q", buf.String(), want)
	}
}

// Output is UTF-8 unless another encoding is asked for. A BOM is added only
// when requested, and asking for one in GBK is a mistake rather than a silent
// no-op.
func TestOutputEncoding(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{{name: "数据", cells: []testCell{
		text(0, 0, "姓名"), text(0, 1, "金额"),
		text(1, 0, "张三"), number(1, 1, 12.5),
	}}})
	want := "姓名,金额\n张三,12.5\n"

	convert := func(t *testing.T, opt Options) []byte {
		t.Helper()
		var buf bytes.Buffer
		if _, err := ConvertFile(input, opt, &buf, nil); err != nil {
			t.Fatalf("ConvertFile(%+v): %v", opt, err)
		}
		return buf.Bytes()
	}

	plain := convert(t, Options{Sheet: "0", Out: "-"})
	if string(plain) != want {
		t.Errorf("UTF-8 output = %q, want %q", plain, want)
	}
	if bytes.HasPrefix(plain, utf8BOM) {
		t.Error("UTF-8 output starts with a BOM, want none")
	}

	withBOM := convert(t, Options{Sheet: "0", Out: "-", BOM: true})
	if !bytes.HasPrefix(withBOM, utf8BOM) || string(withBOM[len(utf8BOM):]) != want {
		t.Errorf("UTF-8 output with BOM = %q", withBOM)
	}

	gbk := convert(t, Options{Sheet: "0", Out: "-", Encoding: "gbk"})
	if bytes.HasPrefix(gbk, utf8BOM) {
		t.Error("GBK output starts with a UTF-8 BOM")
	}
	decoded, err := simplifiedchinese.GBK.NewDecoder().Bytes(gbk)
	if err != nil {
		t.Fatalf("decode GBK output: %v", err)
	}
	if string(decoded) != want {
		t.Errorf("GBK output decodes to %q, want %q", decoded, want)
	}

	if _, err := ConvertFile(input, Options{Sheet: "0", Out: "-", Encoding: "gbk", BOM: true}, io.Discard, nil); err == nil {
		t.Error("GBK with -bom succeeded, want an error")
	}
	if _, err := ConvertFile(input, Options{Sheet: "0", Out: "-", Encoding: "latin1"}, io.Discard, nil); err == nil {
		t.Error("unknown encoding succeeded, want an error")
	}
}

func TestSelectSheetByNameAndIndex(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{
		{name: "First", cells: []testCell{text(0, 0, "one")}},
		{name: "Second", cells: []testCell{text(0, 0, "two")}},
	})

	for _, selection := range []string{"1", "Second"} {
		out := filepath.Join(dir, "out-"+selection)
		outputs, err := ConvertFile(input, Options{Sheet: selection, Out: out}, io.Discard, nil)
		if err != nil {
			t.Fatalf("ConvertFile(%q): %v", selection, err)
		}
		if len(outputs) != 1 || outputs[0].Sheet != "Second" {
			t.Fatalf("ConvertFile(%q) wrote %+v, want only Second", selection, outputs)
		}
		if got := readFile(t, filepath.Join(out, "book_Second.csv")); got != "two\n" {
			t.Errorf("%s = %q, want %q", outputs[0].Path, got, "two\n")
		}
	}

	if _, err := ConvertFile(input, Options{Sheet: "9", Out: dir}, io.Discard, nil); err == nil || !strings.Contains(err.Error(), "outside 0..1") {
		t.Errorf("out of range index error = %v", err)
	}
	if _, err := ConvertFile(input, Options{Sheet: "Nope", Out: dir}, io.Discard, nil); err == nil || !strings.Contains(err.Error(), "not found") {
		t.Errorf("missing sheet error = %v", err)
	}
}

// -out - needs exactly one sheet, and a single sheet may also be written to an
// explicit .csv path whose directory does not exist yet.
func TestSingleSheetOutputTargets(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{
		{name: "First", cells: []testCell{text(0, 0, "one")}},
		{name: "Second", cells: []testCell{text(0, 0, "two")}},
	})

	var buf bytes.Buffer
	outputs, err := ConvertFile(input, Options{Sheet: "First", Out: "-"}, &buf, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if outputs[0].Path != "-" || buf.String() != "one\n" {
		t.Errorf("stdout output = %q, path %q", buf.String(), outputs[0].Path)
	}

	if _, err := ConvertFile(input, Options{Out: "-"}, io.Discard, nil); err == nil || !strings.Contains(err.Error(), "one sheet") {
		t.Errorf("all sheets to stdout error = %v", err)
	}

	explicit := filepath.Join(dir, "nested", "only.csv")
	outputs, err = ConvertFile(input, Options{Sheet: "Second", Out: explicit}, io.Discard, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if outputs[0].Path != explicit {
		t.Errorf("path = %q, want %q", outputs[0].Path, explicit)
	}
	if got := readFile(t, explicit); got != "two\n" {
		t.Errorf("explicit file = %q, want %q", got, "two\n")
	}
}

// A cell value comes from Row.Col, so dates and numbers keep the rendering of
// the number format engine instead of a second implementation in the command.
func TestDatesAndNumbersUseFormatEngine(t *testing.T) {
	input := filepath.Join("..", "..", "testdata", "times.xls")
	var buf bytes.Buffer
	outputs, err := ConvertFile(input, Options{Sheet: "0", Out: "-"}, &buf, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}

	wb, err := xls.Open(input, "")
	if err != nil {
		t.Fatalf("open: %v", err)
	}
	defer wb.Close()
	sheet := wb.GetSheet(0)

	lines := strings.Split(strings.TrimSuffix(buf.String(), "\n"), "\n")
	if len(lines) != outputs[0].Rows {
		t.Fatalf("CSV holds %d lines, want %d", len(lines), outputs[0].Rows)
	}
	for row, line := range lines {
		for col, got := range strings.Split(line, ",") {
			if want := sheet.Row(row).Col(col); got != want {
				t.Errorf("cell %d/%d = %q, want Row.Col %q", row, col, got, want)
			}
		}
	}
	// 8:12 is the built-in time format of the first cell, not its serial number.
	if !strings.Contains(buf.String(), "8:12") || strings.Contains(buf.String(), "0.341666") {
		t.Errorf("time cell was not rendered by the format engine: %q", buf.String())
	}
}

// countingWriter records the size of every Write, which shows whether a sheet
// is streamed or assembled in memory first.
type countingWriter struct {
	chunks []int
}

func (w *countingWriter) Write(p []byte) (int, error) {
	w.chunks = append(w.chunks, len(p))
	return len(p), nil
}

// A long sheet reaches the destination in many bounded writes instead of one
// buffer holding the whole sheet.
func TestLargeSheetIsWrittenInBoundedChunks(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	cells := make([]testCell, 0, 30000*3)
	for row := 0; row < 30000; row++ {
		cells = append(cells,
			text(row, 0, fmt.Sprintf("row-%d", row)),
			number(row, 1, float64(row)),
			text(row, 2, "value"),
		)
	}
	writeXLS(t, input, []testSheet{{name: "Data", cells: cells}})

	destination := &countingWriter{}
	outputs, err := ConvertFile(input, Options{Sheet: "0", Out: "-"}, destination, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if outputs[0].Rows != 30000 {
		t.Fatalf("wrote %d rows, want 30000", outputs[0].Rows)
	}
	if len(destination.chunks) < 2 {
		t.Fatalf("destination saw %d writes, want the sheet streamed in several", len(destination.chunks))
	}
	for _, size := range destination.chunks {
		if size > csvBufferSize {
			t.Fatalf("one write held %d bytes, want at most %d", size, csvBufferSize)
		}
	}
}

func TestListSheets(t *testing.T) {
	dir := t.TempDir()
	input := filepath.Join(dir, "book.xls")
	writeXLS(t, input, []testSheet{
		{name: "Data", cells: []testCell{text(0, 0, "x")}},
		{name: "汇总"},
	})

	var stdout, stderr bytes.Buffer
	if err := run([]string{"-list", input}, &stdout, &stderr); err != nil {
		t.Fatalf("run: %v (stderr %q)", err, stderr.String())
	}
	if want := "0\tData\n1\t汇总\n"; stdout.String() != want {
		t.Errorf("-list = %q, want %q", stdout.String(), want)
	}
}

// biffRecord builds one BIFF record: a two byte id, a two byte body size and
// the body itself.
func biffRecord(id uint16, body []byte) []byte {
	rec := make([]byte, 4+len(body))
	binary.LittleEndian.PutUint16(rec[0:], id)
	binary.LittleEndian.PutUint16(rec[2:], uint16(len(body)))
	copy(rec[4:], body)
	return rec
}

func mustGBK(t *testing.T, value string) []byte {
	t.Helper()
	encoded, err := simplifiedchinese.GBK.NewEncoder().Bytes([]byte(value))
	if err != nil {
		t.Fatalf("encode %q as GBK: %v", value, err)
	}
	return encoded
}

// writeGBKWorkbook writes a BIFF5 workbook whose sheet name and one header cell
// are GBK text, the layout older Chinese Excel files use. withCodepage decides
// whether the file names its encoding or relies on the charset argument.
func writeGBKWorkbook(t *testing.T, path string, withCodepage bool) {
	t.Helper()
	name := mustGBK(t, "数据")
	header := mustGBK(t, "姓名")

	label := new(bytes.Buffer)
	binary.Write(label, binary.LittleEndian, uint16(0)) // row
	binary.Write(label, binary.LittleEndian, uint16(0)) // column
	binary.Write(label, binary.LittleEndian, uint16(0)) // XF
	binary.Write(label, binary.LittleEndian, uint16(len(header)))
	label.Write(header)

	bof := func(sheetType uint16) []byte {
		body := make([]byte, 4)
		binary.LittleEndian.PutUint16(body[0:], 0x0500) // BIFF5
		binary.LittleEndian.PutUint16(body[2:], sheetType)
		return body
	}
	sheetStream := bytes.Join([][]byte{
		biffRecord(0x0809, bof(0x0010)),
		biffRecord(0x0204, label.Bytes()),
		biffRecord(0x000A, nil),
	}, nil)

	globals := func(filepos uint32) []byte {
		boundsheet := new(bytes.Buffer)
		binary.Write(boundsheet, binary.LittleEndian, filepos)
		boundsheet.WriteByte(0) // visible
		boundsheet.WriteByte(0) // worksheet
		boundsheet.WriteByte(byte(len(name)))
		boundsheet.Write(name)

		records := [][]byte{biffRecord(0x0809, bof(0x0005))}
		if withCodepage {
			codepage := make([]byte, 2)
			binary.LittleEndian.PutUint16(codepage, 936)
			records = append(records, biffRecord(0x0042, codepage))
		}
		records = append(records,
			biffRecord(0x0085, boundsheet.Bytes()),
			biffRecord(0x000A, nil),
		)
		return bytes.Join(records, nil)
	}
	// The sheet is named by its offset in the stream, so the globals part is
	// built twice: once to learn its length, once with the real offset.
	placeholder := globals(0)
	stream := append(globals(uint32(len(placeholder))), sheetStream...)

	file, err := os.Create(path)
	if err != nil {
		t.Fatalf("create %s: %v", path, err)
	}
	cfb := ole2.NewWriter()
	if err := cfb.CreateStream("Workbook", stream); err != nil {
		file.Close()
		t.Fatalf("create Workbook stream: %v", err)
	}
	if _, err := cfb.WriteTo(file); err != nil {
		file.Close()
		t.Fatalf("write %s: %v", path, err)
	}
	if err := file.Close(); err != nil {
		t.Fatalf("close %s: %v", path, err)
	}
}

// A GBK workbook with a CODEPAGE record and one without it, which needs the
// -charset argument, both have to produce their Chinese header as UTF-8.
func TestGBKInputWorkbook(t *testing.T) {
	dir := t.TempDir()

	withCodepage := filepath.Join(dir, "codepage.xls")
	writeGBKWorkbook(t, withCodepage, true)
	outputs, err := ConvertFile(withCodepage, Options{Out: filepath.Join(dir, "a")}, io.Discard, nil)
	if err != nil {
		t.Fatalf("ConvertFile: %v", err)
	}
	if outputs[0].Sheet != "数据" {
		t.Errorf("sheet name = %q, want 数据", outputs[0].Sheet)
	}
	if got := readFile(t, filepath.Join(dir, "a", "codepage_数据.csv")); got != "姓名\n" {
		t.Errorf("CSV = %q, want %q", got, "姓名\n")
	}

	noCodepage := filepath.Join(dir, "charset.xls")
	writeGBKWorkbook(t, noCodepage, false)
	var stdout, stderr bytes.Buffer
	args := []string{"-charset", "gbk", "-sheet", "数据", "-out", "-", noCodepage}
	if err := run(args, &stdout, &stderr); err != nil {
		t.Fatalf("run: %v (stderr %q)", err, stderr.String())
	}
	if stdout.String() != "姓名\n" {
		t.Errorf("-charset gbk CSV = %q, want %q", stdout.String(), "姓名\n")
	}
}

func TestSafeSheetName(t *testing.T) {
	cases := map[string]string{
		"Data":    "Data",
		"数据":      "数据",
		"a b":     "a b",
		" a. ":    "a",
		"a/b":     "a_b",
		`a\b:c*d`: "a_b_c_d",
		"..":      "sheet",
		"":        "sheet",
	}
	for name, want := range cases {
		if got := safeSheetName(name); got != want {
			t.Errorf("safeSheetName(%q) = %q, want %q", name, got, want)
		}
	}
}
