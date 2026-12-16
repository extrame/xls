package xls

import (
	"bytes"
	"encoding/binary"
	"math"
	"testing"
)

// A row that holds no cells must still be usable: scanning a sheet from 0 to
// MaxRow used to run into a nil pointer at the first gap.
func TestRowOfMissingRowIsUsable(t *testing.T) {
	ws := &WorkSheet{wb: new(WorkBook), rows: map[uint16]*Row{
		2: {info: &rowInfo{Index: 2}, cols: map[uint16]contentHandler{}},
	}}

	empty := ws.Row(7)
	if empty == nil {
		t.Fatal("Row(7) = nil, want an empty row")
	}
	if got := empty.Col(0); got != "" {
		t.Fatalf("empty row Col(0) = %q, want blank", got)
	}
	if empty.FirstCol() != 0 || empty.LastCol() != 0 {
		t.Fatalf("empty row bounds = %d..%d, want 0..0", empty.FirstCol(), empty.LastCol())
	}
	if ws.HasRow(7) {
		t.Fatal("HasRow(7) = true, want false")
	}
	if !ws.HasRow(2) {
		t.Fatal("HasRow(2) = false, want true")
	}
}

// MaxRow is the last zero based row index, so a full scan ends with <=.
func TestMaxRowIsLastRowIndex(t *testing.T) {
	ws := &WorkSheet{rows: make(map[uint16]*Row)}
	ws.addRow(&rowInfo{Index: 0})
	ws.addRow(&rowInfo{Index: 4})

	if ws.MaxRow != 4 {
		t.Fatalf("MaxRow = %d, want 4", ws.MaxRow)
	}
	for i := 0; i <= int(ws.MaxRow); i++ {
		if row := ws.Row(i); row == nil {
			t.Fatalf("Row(%d) = nil during a full scan", i)
		}
	}
}

// A LABELSST cell whose index is outside the shared string table must read as
// blank instead of panicking.
func TestLabelsstColOutOfRange(t *testing.T) {
	wb := &WorkBook{sst: []string{"only"}}

	if got := (&LabelsstCol{Sst: 1}).String(wb); len(got) != 1 || got[0] != "" {
		t.Fatalf("out of range label = %q, want one blank", got)
	}
	if got := (&LabelsstCol{Sst: 0}).String(wb); len(got) != 1 || got[0] != "only" {
		t.Fatalf("valid label = %q, want [only]", got)
	}
}

// biffRecord builds one BIFF record: a two byte id, a two byte body size and
// the body itself.
func biffRecord(id uint16, body []byte) []byte {
	out := make([]byte, 4+len(body))
	binary.LittleEndian.PutUint16(out[0:], id)
	binary.LittleEndian.PutUint16(out[2:], uint16(len(body)))
	copy(out[4:], body)
	return out
}

// rowRecord builds a ROW record that declares the column bounds of one row.
func rowRecord(index, first, last uint16) []byte {
	body := make([]byte, 16)
	binary.LittleEndian.PutUint16(body[0:], index)
	binary.LittleEndian.PutUint16(body[2:], first)
	binary.LittleEndian.PutUint16(body[4:], last)
	return biffRecord(0x208, body)
}

// cellRecord builds one cell record: rw, col, then the rest of the body.
func cellRecord(id uint16, row, col uint16, rest ...[]byte) []byte {
	body := make([]byte, 4)
	binary.LittleEndian.PutUint16(body[0:], row)
	binary.LittleEndian.PutUint16(body[2:], col)
	for _, part := range rest {
		body = append(body, part...)
	}
	return biffRecord(id, body)
}

// sheetStream joins records into the byte stream a sheet is parsed from,
// framed by a BIFF8 BOF and an EOF.
func sheetStream(records ...[]byte) []byte {
	stream := biffRecord(0x809, make([]byte, 16))
	for _, r := range records {
		stream = append(stream, r...)
	}
	return append(stream, biffRecord(0x0A, nil)...)
}

// Boolean and error cells used to be dropped, which shifted every later value
// of the row into the wrong column.
func TestSheetReadsBoolErrCells(t *testing.T) {
	trueCell := cellRecord(0x205, 0, 0, []byte{0, 0, 1, 0})
	falseCell := cellRecord(0x205, 0, 1, []byte{0, 0, 0, 0})
	divCell := cellRecord(0x205, 0, 2, []byte{0, 0, 0x07, 1})

	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(rowRecord(0, 0, 2), trueCell, falseCell, divCell)))

	got := []string{ws.Row(0).Col(0), ws.Row(0).Col(1), ws.Row(0).Col(2)}
	want := []string{"TRUE", "FALSE", "#DIV/0!"}
	for i := range want {
		if got[i] != want[i] {
			t.Fatalf("row 0 col %d = %q, want %q", i, got[i], want[i])
		}
	}
}

// A BIFF5 rich text cell holds the characters in either one or two byte form.
func TestSheetReadsRStringCells(t *testing.T) {
	// count 5, grbit 0, "hello"
	plain := cellRecord(0x0D6, 0, 0, []byte{0, 0, 5, 0, 0}, []byte("hello"))
	// count 2, grbit 1, "表格" as UTF-16LE
	wide := cellRecord(0x0D6, 0, 1, []byte{0, 0, 2, 0, 1}, []byte{0x68, 0x88, 0x3C, 0x68})

	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(rowRecord(0, 0, 1), plain, wide)))

	if got := ws.Row(0).Col(0); got != "hello" {
		t.Fatalf("col 0 = %q, want hello", got)
	}
	if got := ws.Row(0).Col(1); got != "表格" {
		t.Fatalf("col 1 = %q, want 表格", got)
	}
}

// A hyperlink record decorates a cell instead of replacing it. Storing the link
// as the cell content hid the value and turned the cell into link text.
func TestHyperlinkKeepsCellValue(t *testing.T) {
	wb := &WorkBook{sst: []string{"mail@example.com"}}
	ws := &WorkSheet{wb: wb, rows: map[uint16]*Row{}}

	ws.addContent(0, &LabelsstCol{Col: Col{RowB: 0, FirstColB: 0}, Sst: 0})
	link := &HyperLink{Description: "mail@example.com", Url: "mailto:mail@example.com", IsUrl: true}
	link.CellRange = CellRange{FirstRowB: 0, LastRowB: 0, FristColB: 0, LastColB: 0}
	ws.addContent(0, link)

	if got := ws.Row(0).Col(0); got != "mail@example.com" {
		t.Fatalf("col 0 = %q, want the cell value", got)
	}
}

// numberRecord builds a NUMBER cell that holds value at row 0, column 0.
func numberRecord(value float64) []byte {
	body := make([]byte, 14)
	binary.LittleEndian.PutUint64(body[6:], math.Float64bits(value))
	return biffRecord(0x203, body)
}

// A sheet is parsed from its own offset to the offset of the next one. Without
// that bound a sheet whose end record is missing keeps reading, and the records
// of the following sheet end up in the wrong sheet.
func TestSheetParseStopsAtNextSheet(t *testing.T) {
	first := biffRecord(0x809, make([]byte, 16))
	first = append(first, rowRecord(0, 0, 0)...)
	first = append(first, numberRecord(3.14)...)

	second := biffRecord(0x809, make([]byte, 16))
	second = append(second, rowRecord(0, 0, 0)...)
	second = append(second, numberRecord(2.71)...)
	second = append(second, biffRecord(0x0A, nil)...)

	stream := append(append([]byte{}, first...), second...)
	wb := &WorkBook{rs: bytes.NewReader(stream), Formats: map[uint16]*Format{}}
	one := &WorkSheet{bs: &boundsheet{Filepos: 0}, wb: wb}
	two := &WorkSheet{bs: &boundsheet{Filepos: uint32(len(first))}, wb: wb}
	wb.sheets = []*WorkSheet{one, two}

	wb.prepareSheet(one)
	if got := one.Row(0).Col(0); got != "3.14" {
		t.Fatalf("first sheet col 0 = %q, want 3.14", got)
	}

	wb.prepareSheet(two)
	if got := two.Row(0).Col(0); got != "2.71" {
		t.Fatalf("second sheet col 0 = %q, want 2.71", got)
	}
}
