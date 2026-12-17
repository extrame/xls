package xls

import (
	"bytes"
	"encoding/binary"
	"math"
	"strconv"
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
	ws.addRange(link, link)

	if got := ws.Row(0).Col(0); got != "mail@example.com" {
		t.Fatalf("col 0 = %q, want the cell value", got)
	}
	// The link is still reachable even though the cell value won.
	if got := ws.Hyperlink(0, 0); got == nil || got.Url != "mailto:mail@example.com" {
		t.Fatalf("Hyperlink(0, 0) = %v, want the mailto target", got)
	}
}

// A cell whose only record is the hyperlink shows the text stored in that
// record. The target used to be appended to it as "text(target)", which is why
// reading such a cell looked like reading the link.
func TestHyperlinkOnlyCellShowsText(t *testing.T) {
	ws := &WorkSheet{wb: new(WorkBook), rows: map[uint16]*Row{}}
	link := &HyperLink{Description: "acme", Url: "https://acme.example/", IsUrl: true}
	link.CellRange = CellRange{FirstRowB: 0, LastRowB: 0, FristColB: 0, LastColB: 0}
	ws.addRange(link, link)

	if got := ws.Row(0).Col(0); got != "acme" {
		t.Fatalf("col 0 = %q, want the linked text", got)
	}
	if got := ws.Hyperlink(0, 0); got == nil || got.Url != "https://acme.example/" {
		t.Fatalf("Hyperlink(0, 0) = %v, want the url", got)
	}
	if ws.Hyperlink(1, 0) != nil {
		t.Fatal("Hyperlink(1, 0) is set, want nil")
	}
}

// hlinkRecord builds a HLINK record as Excel writes it: the cell range, the
// stream header the parser skips, the flags, then the display text and a URL
// moniker.
func hlinkRecord(row, col uint16, text, url string) []byte {
	body := make([]byte, 8)
	binary.LittleEndian.PutUint16(body[0:], row)
	binary.LittleEndian.PutUint16(body[2:], row)
	binary.LittleEndian.PutUint16(body[4:], col)
	binary.LittleEndian.PutUint16(body[6:], col)
	// StdHlink CLSID and stream version.
	body = append(body, 0xD0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11,
		0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B)
	body = append(body, 0x02, 0x00, 0x00, 0x00)
	// fHasDisplayName and fMoniker.
	body = append(body, 0x15, 0x00, 0x00, 0x00)

	body = append(body, utf16RecordString(text, false)...)
	// URL moniker CLSID, then the target as a counted UTF-16 string.
	body = append(body, 0xE0, 0xC9, 0xEA, 0x79, 0xF9, 0xBA, 0xCE, 0x11,
		0x8C, 0x82, 0x00, 0xAA, 0x00, 0x4B, 0xA9, 0x0B)
	body = append(body, utf16RecordString(url, true)...)
	return biffRecord(0x1B8, body)
}

// utf16RecordString writes a counted UTF-16 string with its terminator. The
// display name of a HLINK record counts characters, the target counts bytes.
func utf16RecordString(s string, inBytes bool) []byte {
	runes := []rune(s)
	n := uint32(len(runes) + 1)
	if inBytes {
		n *= 2
	}
	out := make([]byte, 4)
	binary.LittleEndian.PutUint32(out[0:], n)
	for _, r := range runes {
		out = binary.LittleEndian.AppendUint16(out, uint16(r))
	}
	return append(out, 0, 0)
}

// The display text of a HLINK record is the cell text, and the target is
// available separately.
func TestParseHyperlinkRecord(t *testing.T) {
	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(hlinkRecord(0, 0, "acme", "https://acme.example/"))))

	if got := ws.Row(0).Col(0); got != "acme" {
		t.Fatalf("col 0 = %q, want the linked text", got)
	}
	link := ws.Hyperlink(0, 0)
	if link == nil || link.Url != "https://acme.example/" {
		t.Fatalf("Hyperlink(0, 0) = %v, want the url", link)
	}
}

// numberRecord builds a NUMBER cell that holds value at row 0, column 0.
func numberRecord(value float64) []byte {
	body := make([]byte, 14)
	binary.LittleEndian.PutUint64(body[6:], math.Float64bits(value))
	return biffRecord(0x203, body)
}

// formulaRecord builds a FORMULA cell without tokens, so the cell only carries
// the result of its last evaluation.
func formulaRecord(row, col uint16, result [8]byte) []byte {
	body := make([]byte, 22)
	binary.LittleEndian.PutUint16(body[0:], row)
	binary.LittleEndian.PutUint16(body[2:], col)
	copy(body[6:], result[:])
	return biffRecord(0x0006, body)
}

// numberResult is the cached result of a formula that computed a number.
func numberResult(value float64) [8]byte {
	var out [8]byte
	binary.LittleEndian.PutUint64(out[:], math.Float64bits(value))
	return out
}

// taggedResult is the cached result of a formula whose value is not a number:
// kind 1 a boolean, 2 an error, 0 a string and 3 an empty cell.
func taggedResult(kind, payload byte) [8]byte {
	out := [8]byte{}
	out[0] = kind
	out[2] = payload
	out[6], out[7] = 0xFF, 0xFF
	return out
}

// A formula cell used to read back as the literal text "FormulaCol". The value
// Excel last computed for the formula is stored in the cell itself.
func TestSheetReadsFormulaResults(t *testing.T) {
	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 3),
		formulaRecord(0, 0, numberResult(3.14)),
		formulaRecord(0, 1, taggedResult(1, 1)),
		formulaRecord(0, 2, taggedResult(2, 0x07)),
	)))

	for i, want := range []string{"3.14", "TRUE", "#DIV/0!"} {
		if got := ws.Row(0).Col(i); got != want {
			t.Fatalf("col %d = %q, want %q", i, got, want)
		}
	}
}

// A formula that returned text keeps it in the STRING record that follows.
func TestSheetReadsFormulaStringResult(t *testing.T) {
	text := append([]byte{5, 0, 0}, []byte("hello")...)
	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 0),
		formulaRecord(0, 0, taggedResult(0, 0)),
		biffRecord(0x207, text),
	)))

	if got := ws.Row(0).Col(0); got != "hello" {
		t.Fatalf("col 0 = %q, want hello", got)
	}
}

// The numeric result of a formula is also the value the comparison helper needs.
func TestRowCellNumberOfFormula(t *testing.T) {
	wb := &WorkBook{Formats: map[uint16]*Format{}}
	ws := &WorkSheet{wb: wb}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 0),
		formulaRecord(0, 0, numberResult(42)),
	)))

	value, ok := ws.Row(0).cellNumber(0)
	if !ok || value != 42 {
		t.Fatalf("cellNumber = %v, %v, want 42, true", value, ok)
	}
	if _, ok := ws.Row(0).cellNumber(1); ok {
		t.Fatal("cellNumber of an empty cell reported a number")
	}
}

// A row is not limited to the 256 columns the BIFF8 specification allows for a
// file written by Excel: writers outside the specification do produce wider
// rows, and every column of such a row has to read back. The column count is
// read from a 16 bit field, so nothing in the parser stops at 255.
func TestSheetReadsWideRow(t *testing.T) {
	const cols = 900
	records := [][]byte{rowRecord(0, 0, cols-1)}
	for c := 0; c < cols; c++ {
		body := make([]byte, 14)
		binary.LittleEndian.PutUint16(body[0:], 0)
		binary.LittleEndian.PutUint16(body[2:], uint16(c))
		binary.LittleEndian.PutUint64(body[6:], math.Float64bits(float64(c)))
		records = append(records, biffRecord(0x203, body))
	}

	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(records...)))

	row := ws.Row(0)
	if got := row.LastCol(); got != cols-1 {
		t.Fatalf("LastCol = %d, want %d", got, cols-1)
	}
	for _, c := range []int{0, 254, 255, 256, 567, cols - 1} {
		if got := row.Col(c); got != strconv.Itoa(c) {
			t.Errorf("Col(%d) = %q, want %d", c, got, c)
		}
	}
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

// rkIntegerScaled encodes a whole number that is stored divided by 100.
func rkIntegerScaled(value int32) RK {
	return RK(uint32(value)<<2 | 3)
}

// rkFloat encodes an RK cell that holds the high 30 bits of a float64, which is
// all the format keeps; scaled stores the value divided by 100.
func rkFloat(value float64, scaled bool) RK {
	rk := uint32(math.Float64bits(value)>>32) &^ 0x3
	if scaled {
		rk |= 1
	}
	return RK(rk)
}

// rkRest builds the XF and RK fields a single cell record carries.
func rkRest(rk RK) []byte {
	rest := make([]byte, 6)
	binary.LittleEndian.PutUint32(rest[2:], uint32(rk))
	return rest
}

// Excel stores most numbers in RK records: one field carries either a small
// integer or the high 30 bits of a float, with an optional division by 100.
func TestSheetReadsRkCells(t *testing.T) {
	ws := &WorkSheet{wb: &WorkBook{Formats: map[uint16]*Format{}}}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 2),
		cellRecord(0x27E, 0, 0, rkRest(rkInteger(42))),
		cellRecord(0x27E, 0, 1, rkRest(rkIntegerScaled(12345))),
		cellRecord(0x27E, 0, 2, rkRest(rkFloat(3.25, false))),
	)))

	want := []string{"42", "123.45", "3.25"}
	for i, text := range want {
		if got := ws.Row(0).Col(i); got != text {
			t.Errorf("col %d = %q, want %q", i, got, text)
		}
	}
	for i, value := range []float64{42, 123.45, 3.25} {
		if got, ok := ws.Row(0).cellNumber(i); !ok || got != value {
			t.Errorf("cellNumber(%d) = %v, %v, want %v", i, got, ok, value)
		}
	}
}

// A MULRK record packs a run of RK cells that share one row into one record.
func TestSheetReadsMulrkCells(t *testing.T) {
	ws := &WorkSheet{wb: &WorkBook{Formats: map[uint16]*Format{}}}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 4, 6),
		mulrkRecord(0, 4,
			XfRk{Rk: rkInteger(1)},
			XfRk{Rk: rkIntegerScaled(200)},
			XfRk{Rk: rkFloat(0.5, false)},
		),
	)))

	want := []string{"1", "2", "0.5"}
	for i, text := range want {
		if got := ws.Row(0).Col(4 + i); got != text {
			t.Errorf("col %d = %q, want %q", 4+i, got, text)
		}
	}
	if got := ws.Row(0).Col(3); got != "" {
		t.Errorf("col 3 = %q, want blank", got)
	}
	for i, value := range []float64{1, 2, 0.5} {
		if got, ok := ws.Row(0).cellNumber(4 + i); !ok || got != value {
			t.Errorf("cellNumber(%d) = %v, %v, want %v", 4+i, got, ok, value)
		}
	}
}

// mergedCellsRecord builds a MERGEDCELLS record: the number of ranges and
// then eight bytes per range, holding the first and last row and the first
// and last column of the range.
func mergedCellsRecord(ranges ...[]uint16) []byte {
	body := make([]byte, 2)
	binary.LittleEndian.PutUint16(body[0:], uint16(len(ranges)))
	for _, r := range ranges {
		for _, v := range r {
			body = binary.LittleEndian.AppendUint16(body, v)
		}
	}
	return biffRecord(0x0E5, body)
}

// A merged range keeps its value in the first cell, so the range of the merged
// cells is what tells a reader where that value belongs.
func TestSheetReadsMergedCells(t *testing.T) {
	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 1),
		mergedCellsRecord([]uint16{0, 2, 0, 1}, []uint16{4, 5, 3, 6}),
	)))

	merged := ws.MergedCells()
	if len(merged) != 2 {
		t.Fatalf("MergedCells() = %d ranges, want 2", len(merged))
	}
	if merged[0] != (CellRange{FirstRowB: 0, LastRowB: 2, FristColB: 0, LastColB: 1}) {
		t.Errorf("first range = %+v, want rows 0..2 cols 0..1", merged[0])
	}
	if merged[1] != (CellRange{FirstRowB: 4, LastRowB: 5, FristColB: 3, LastColB: 6}) {
		t.Errorf("second range = %+v, want rows 4..5 cols 3..6", merged[1])
	}

	range_, ok := ws.MergedRange(1, 1)
	if !ok || range_ != merged[0] {
		t.Errorf("MergedRange(1, 1) = %+v, %v, want the first range", range_, ok)
	}
	if _, ok := ws.MergedRange(3, 0); ok {
		t.Error("MergedRange(3, 0) reported a range, want none")
	}
	if _, ok := ws.MergedRange(4, 4); !ok {
		t.Error("MergedRange(4, 4) reported no range, want the second one")
	}
}

// A record that claims more ranges than it holds must not read past the end of
// the record.
func TestSheetReadsTruncatedMergedCells(t *testing.T) {
	body := make([]byte, 2)
	binary.LittleEndian.PutUint16(body[0:], 10)
	body = append(body, 0, 0, 1, 0, 0, 0, 1, 0)

	ws := &WorkSheet{wb: new(WorkBook)}
	ws.parse(bytes.NewReader(sheetStream(mergedCellsRecordFromBody(body))))

	if got := len(ws.MergedCells()); got != 1 {
		t.Fatalf("MergedCells() = %d ranges, want 1", got)
	}
}

// mergedCellsRecordFromBody builds a MERGEDCELLS record from a body that is
// already laid out.
func mergedCellsRecordFromBody(body []byte) []byte {
	return biffRecord(0x0E5, body)
}

// A cell the file stores as text stays text even when its characters are
// digits: the record tells the kinds apart, so a reader must not guess.
func TestDigitTextCellStaysText(t *testing.T) {
	ws := &WorkSheet{wb: &WorkBook{Formats: map[uint16]*Format{}, sst: []string{"123", "1.5"}}}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 1),
		cellRecord(0xFD, 0, 0, []byte{0, 0}, []byte{0, 0, 0, 0}),
		cellRecord(0xFD, 0, 1, []byte{0, 0}, []byte{1, 0, 0, 0}),
	)))

	for i, text := range []string{"123", "1.5"} {
		if got := ws.Row(0).Col(i); got != text {
			t.Errorf("col %d = %q, want %q", i, got, text)
		}
		if value, ok := ws.Row(0).cellNumber(i); ok {
			t.Errorf("cellNumber(%d) = %v, want no number", i, value)
		}
	}
}
