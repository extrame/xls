package xls

import "testing"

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
