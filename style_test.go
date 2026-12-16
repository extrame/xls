package xls

import (
	"bytes"
	"encoding/binary"
	"math"
	"testing"
)

// styleWorkBook builds a workbook whose XF records point at one font and at
// both a built-in and a user defined number format.
func styleWorkBook() *WorkBook {
	wb := &WorkBook{
		Xfs:     make([]st_xf_data, 5),
		Fonts:   []Font{{Info: &FontInfo{Bold: 700}, Name: "Arial"}},
		Formats: map[uint16]*Format{164: {str: `0.00" kg"`}},
	}
	wb.Xfs[0] = &Xf8{Format: 0} // General
	wb.Xfs[1] = &Xf8{Font: 0, Format: 14}
	wb.Xfs[2] = &Xf8{Font: 0, Format: 164, Align: 0x02, Rotation: 0xFF, Ident: 0x01, Usedattr: 0x04}
	wb.Xfs[3] = &Xf8{Font: 7, Format: 0} // font index out of range
	wb.Xfs[4] = &Xf5{Font: 0, Format: 164}
	return wb
}

// styledNumberRecord builds a NUMBER cell that names the XF record it uses.
func styledNumberRecord(row, col, xf uint16, value float64) []byte {
	body := make([]byte, 14)
	binary.LittleEndian.PutUint16(body[0:], row)
	binary.LittleEndian.PutUint16(body[2:], col)
	binary.LittleEndian.PutUint16(body[4:], xf)
	binary.LittleEndian.PutUint64(body[6:], math.Float64bits(value))
	return biffRecord(0x203, body)
}

// mulrkRecord builds one MULRK record, a run of numbers that each carry their
// own XF record.
func mulrkRecord(row, first uint16, cells ...XfRk) []byte {
	body := binary.LittleEndian.AppendUint16(nil, row)
	body = binary.LittleEndian.AppendUint16(body, first)
	for _, cell := range cells {
		body = binary.LittleEndian.AppendUint16(body, cell.Index)
		body = binary.LittleEndian.AppendUint32(body, uint32(cell.Rk))
	}
	body = binary.LittleEndian.AppendUint16(body, first+uint16(len(cells))-1)
	return biffRecord(0x0BD, body)
}

// mulblankRecord builds one MULBLANK record, a run of blank cells that each
// carry their own XF record.
func mulblankRecord(row, first uint16, xfs ...uint16) []byte {
	body := binary.LittleEndian.AppendUint16(nil, row)
	body = binary.LittleEndian.AppendUint16(body, first)
	for _, xf := range xfs {
		body = binary.LittleEndian.AppendUint16(body, xf)
	}
	body = binary.LittleEndian.AppendUint16(body, first+uint16(len(xfs))-1)
	return biffRecord(0x0BE, body)
}

// rkInteger encodes a whole number into the compact RK form.
func rkInteger(value int32) RK {
	return RK(uint32(value)<<2 | 2)
}

// A cell stores an index into the XF records: the style has to name the format
// and the font of that record, and the value keeps being rendered with it.
func TestRowStyleOfNumberCell(t *testing.T) {
	ws := &WorkSheet{wb: styleWorkBook()}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 1),
		styledNumberRecord(0, 0, 1, 31319),
		styledNumberRecord(0, 1, 2, 12.345),
	)))

	row := ws.Row(0)
	style, ok := row.Style(0)
	if !ok {
		t.Fatal("Style(0) reports no style, want the XF record of the cell")
	}
	if style.Index != 1 {
		t.Errorf("Style(0).Index = %d, want 1", style.Index)
	}
	if style.Format != "m/d/yy" {
		t.Errorf("Style(0).Format = %q, want m/d/yy", style.Format)
	}
	if style.Font == nil || style.Font.Name != "Arial" {
		t.Errorf("Style(0).Font = %+v, want the Arial font", style.Font)
	}
	if style.Align != 0 || style.Rotation != 0 {
		t.Errorf("Style(0) alignment = %#x/%#x, want zero", style.Align, style.Rotation)
	}
	if got := row.Col(0); got != "9/29/85" {
		t.Errorf("Col(0) = %q, want 9/29/85", got)
	}

	style, ok = row.Style(1)
	if !ok {
		t.Fatal("Style(1) reports no style, want the XF record of the cell")
	}
	if style.Format != `0.00" kg"` {
		t.Errorf("Style(1).Format = %q, want the user defined format", style.Format)
	}
	if style.Align != 0x02 || style.Rotation != 0xFF || style.Ident != 0x01 || style.Usedattr != 0x04 {
		t.Errorf("Style(1) attributes = %#x/%#x/%#x/%#x, want 0x2/0xff/0x1/0x4",
			style.Align, style.Rotation, style.Ident, style.Usedattr)
	}
	if got := row.Col(1); got != "12.35 kg" {
		t.Errorf("Col(1) = %q, want 12.35 kg", got)
	}

	if _, ok := row.Style(9); ok {
		t.Error("Style(9) reports a style for a column the row does not hold")
	}
}

// A record that spans several columns stores one XF record per cell, so the
// style follows the column rather than the record.
func TestRowStyleOfMultiColumnRecords(t *testing.T) {
	ws := &WorkSheet{wb: styleWorkBook()}
	ws.parse(bytes.NewReader(sheetStream(
		rowRecord(0, 0, 2),
		mulrkRecord(0, 0,
			XfRk{Index: 0, Rk: rkInteger(42)},
			XfRk{Index: 2, Rk: rkInteger(7)},
			XfRk{Index: 1, Rk: rkInteger(9)},
		),
		mulblankRecord(1, 0, 0, 2),
	)))

	row := ws.Row(0)
	for col, want := range map[int]uint16{0: 0, 1: 2, 2: 1} {
		style, ok := row.Style(col)
		if !ok {
			t.Fatalf("Style(%d) reports no style, want XF %d", col, want)
		}
		if style.Index != want {
			t.Errorf("Style(%d).Index = %d, want %d", col, style.Index, want)
		}
	}
	if style, _ := row.Style(1); style.Format != `0.00" kg"` {
		t.Errorf("Style(1).Format = %q, want the user defined format", style.Format)
	}
	if got := row.Col(0); got != "42" {
		t.Errorf("Col(0) = %q, want 42", got)
	}

	style, ok := ws.Row(1).Style(1)
	if !ok {
		t.Fatal("Style(1) of the blank run reports no style, want an XF record")
	}
	if style.Index != 2 {
		t.Errorf("Style(1) of the blank run = %d, want 2", style.Index)
	}
}

// A style needs an XF record the workbook actually holds.
func TestWorkBookStyle(t *testing.T) {
	wb := styleWorkBook()

	style := wb.Style(3)
	if style.Format != "General" {
		t.Errorf("Style(3).Format = %q, want General", style.Format)
	}
	if style.Font != nil {
		t.Errorf("Style(3).Font = %+v, want nil for a missing font", style.Font)
	}

	// BIFF5 has no alignment fields, so they stay zero.
	style = wb.Style(4)
	if style.Format != `0.00" kg"` {
		t.Errorf("Style(4).Format = %q, want the user defined format", style.Format)
	}
	if style.Align != 0 || style.Rotation != 0 || style.Ident != 0 || style.Usedattr != 0 {
		t.Errorf("Style(4) attributes = %#x/%#x/%#x/%#x, want zero",
			style.Align, style.Rotation, style.Ident, style.Usedattr)
	}

	style = wb.Style(99)
	if style.Index != 99 {
		t.Errorf("Style(99).Index = %d, want 99", style.Index)
	}
	if style.Format != "" || style.Font != nil {
		t.Errorf("Style(99) = %+v, want the zero style", style)
	}
}
