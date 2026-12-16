package xls

import (
	"bytes"
	"strings"
	"testing"
)

// writeBook writes a workbook and reads it back through the parser, so every
// assertion runs against the file a caller would get.
func writeBook(t *testing.T, wb *WorkBook) *WorkBook {
	t.Helper()
	var buf bytes.Buffer
	if _, err := wb.WriteTo(&buf); err != nil {
		t.Fatalf("WriteTo: %v", err)
	}
	read, err := OpenReader(bytes.NewReader(buf.Bytes()), "")
	if err != nil {
		t.Fatalf("OpenReader: %v", err)
	}
	return read
}

func TestWriteRoundTrip(t *testing.T) {
	wb := NewWorkBook()
	first, err := wb.AddSheet("Data")
	if err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	cells := []struct {
		row, col int
		text     string
	}{
		{0, 0, "name"},
		{0, 1, "amount"},
		{1, 0, "中文"},
		{1, 1, "中文"},
		{2, 0, "plain ascii"},
		{2, 1, "tail"},
	}
	for _, cell := range cells {
		if err := first.SetString(cell.row, cell.col, cell.text); err != nil {
			t.Fatalf("SetString(%d,%d): %v", cell.row, cell.col, err)
		}
	}
	numbers := []struct {
		row, col int
		value    float64
	}{
		{1, 2, 1.5},
		{2, 2, -42},
		{3, 0, 0},
		{3, 1, 1234567.25},
	}
	for _, cell := range numbers {
		if err := first.SetNumber(cell.row, cell.col, cell.value); err != nil {
			t.Fatalf("SetNumber(%d,%d): %v", cell.row, cell.col, err)
		}
	}
	second, err := wb.AddSheet("Summary")
	if err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	if err := second.SetString(0, 0, "Total"); err != nil {
		t.Fatalf("SetString: %v", err)
	}

	read := writeBook(t, wb)
	if read.NumSheets() != 2 {
		t.Fatalf("NumSheets = %d, want 2", read.NumSheets())
	}
	if got := read.GetSheet(0); got == nil || got.Name != "Data" {
		t.Fatalf("sheet 0 = %#v, want name Data", got)
	}
	if got := read.GetSheet(1); got == nil || got.Name != "Summary" {
		t.Fatalf("sheet 1 = %#v, want name Summary", got)
	}

	sheet := read.GetSheet(0)
	for _, cell := range cells {
		if got := sheet.Row(cell.row).Col(cell.col); got != cell.text {
			t.Errorf("row %d col %d = %q, want %q", cell.row, cell.col, got, cell.text)
		}
	}
	for _, cell := range numbers {
		want := generalNumber(cell.value)
		if got := sheet.Row(cell.row).Col(cell.col); got != want {
			t.Errorf("row %d col %d = %q, want %q", cell.row, cell.col, got, want)
		}
		value, ok := sheet.Row(cell.row).cellNumber(cell.col)
		if !ok || value != cell.value {
			t.Errorf("row %d col %d number = %v (%t), want %v", cell.row, cell.col, value, ok, cell.value)
		}
	}
	if got := read.GetSheet(1).Row(0).Col(0); got != "Total" {
		t.Errorf("Summary A1 = %q, want Total", got)
	}
}

func TestWriteLongSharedStringTable(t *testing.T) {
	wb := NewWorkBook()
	sheet, err := wb.AddSheet("Sheet1")
	if err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	// Enough text to pass the 8224 byte record limit several times, which
	// forces the table over CONTINUE records.
	const count = 500
	for i := 0; i < count; i++ {
		if err := sheet.SetString(i, 0, strings.Repeat("x", 40)+generalNumber(float64(i))); err != nil {
			t.Fatalf("SetString: %v", err)
		}
	}
	read := writeBook(t, wb)
	got := read.GetSheet(0)
	for i := 0; i < count; i++ {
		want := strings.Repeat("x", 40) + generalNumber(float64(i))
		if value := got.Row(i).Col(0); value != want {
			t.Fatalf("row %d = %q, want %q", i, value, want)
		}
	}
}

func TestWriteSharedStringsAreDeduplicated(t *testing.T) {
	sst := newSharedStrings()
	first := sst.add("repeat")
	second := sst.add("repeat")
	if first != second {
		t.Errorf("index = %d, %d, want the same index", first, second)
	}
	if len(sst.list) != 1 {
		t.Errorf("unique strings = %d, want 1", len(sst.list))
	}
	if sst.total != 2 {
		t.Errorf("total strings = %d, want 2", sst.total)
	}
}

func TestWriteRejectsLongSingleString(t *testing.T) {
	wb := NewWorkBook()
	sheet, err := wb.AddSheet("Sheet1")
	if err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	if err := sheet.SetString(0, 0, strings.Repeat("a", maxRecordBody)); err != nil {
		t.Fatalf("SetString: %v", err)
	}
	var buf bytes.Buffer
	if _, err := wb.WriteTo(&buf); err == nil {
		t.Fatal("WriteTo accepted a string that does not fit in one record")
	}
}

func TestWriteSheetNameErrors(t *testing.T) {
	wb := NewWorkBook()
	if _, err := wb.AddSheet(""); err == nil {
		t.Error("empty sheet name accepted")
	}
	if _, err := wb.AddSheet(strings.Repeat("a", 32)); err == nil {
		t.Error("32 character sheet name accepted")
	}
	if _, err := wb.AddSheet("bad/name"); err == nil {
		t.Error("sheet name with a slash accepted")
	}
	if _, err := wb.AddSheet("Data"); err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	if _, err := wb.AddSheet("data"); err == nil {
		t.Error("sheet name differing only in case accepted")
	}
}

func TestWriteCellOutOfRange(t *testing.T) {
	wb := NewWorkBook()
	sheet, err := wb.AddSheet("Sheet1")
	if err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	if err := sheet.SetString(-1, 0, "x"); err == nil {
		t.Error("negative row accepted")
	}
	if err := sheet.SetString(0x10000, 0, "x"); err == nil {
		t.Error("row 65536 accepted")
	}
	if err := sheet.SetString(0, -1, "x"); err == nil {
		t.Error("negative column accepted")
	}
	if err := sheet.SetNumber(0, 256, 1); err == nil {
		t.Error("column 256 accepted")
	}
}

func TestWriteEmptyWorkBook(t *testing.T) {
	var buf bytes.Buffer
	if _, err := NewWorkBook().WriteTo(&buf); err == nil {
		t.Fatal("WriteTo accepted a workbook without sheets")
	}
}

func TestWriteEmptySheet(t *testing.T) {
	wb := NewWorkBook()
	if _, err := wb.AddSheet("Empty"); err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	read := writeBook(t, wb)
	sheet := read.GetSheet(0)
	if sheet == nil || sheet.Name != "Empty" {
		t.Fatalf("sheet = %#v, want name Empty", sheet)
	}
	if !sheet.Row(0).IsEmpty() {
		t.Error("empty sheet reports a cell")
	}
}

func TestWriteReadBackIsStable(t *testing.T) {
	wb := NewWorkBook()
	sheet, err := wb.AddSheet("Sheet1")
	if err != nil {
		t.Fatalf("AddSheet: %v", err)
	}
	if err := sheet.SetString(0, 0, "text"); err != nil {
		t.Fatalf("SetString: %v", err)
	}
	if err := sheet.SetNumber(1, 1, 3.25); err != nil {
		t.Fatalf("SetNumber: %v", err)
	}
	first := writeBook(t, wb)
	second := writeBook(t, first)
	if got := second.GetSheet(0).Row(0).Col(0); got != "text" {
		t.Errorf("A1 = %q, want text", got)
	}
	if got := second.GetSheet(0).Row(1).Col(1); got != "3.25" {
		t.Errorf("B2 = %q, want 3.25", got)
	}
}
