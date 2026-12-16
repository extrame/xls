package xls

import "testing"

// A MULBLANK record whose last column precedes its first holds no cells.
// Row.Col used to index into the empty result and panic.
func TestRowColEmptyRun(t *testing.T) {
	empty := &MulBlankCol{Col: Col{RowB: 4, FirstColB: 34}, LastColB: 33}
	row := &Row{cols: map[uint16]contentHandler{34: empty}}
	if got := row.Col(34); got != "" {
		t.Fatalf("empty run cell = %q, want blank", got)
	}

	// a run that does cover the column must still resolve through the scan path
	run := &MulBlankCol{Col: Col{RowB: 4, FirstColB: 10}, Xfs: []uint16{1, 2, 3}, LastColB: 12}
	row = &Row{cols: map[uint16]contentHandler{10: run}}
	if got := row.Col(11); got != "" {
		t.Fatalf("blank run cell = %q, want blank", got)
	}
	// a run whose declared range exceeds its cells must not panic either
	short := &MulBlankCol{Col: Col{RowB: 4, FirstColB: 20}, Xfs: []uint16{1}, LastColB: 25}
	row = &Row{cols: map[uint16]contentHandler{20: short}}
	if got := row.Col(24); got != "" {
		t.Fatalf("short run cell = %q, want blank", got)
	}
}

// A row without cells reports empty, whether the sheet holds no record for it
// or the record carries no cell record at all. Callers use this to skip blank
// rows instead of reading every column of them.
func TestRowIsEmpty(t *testing.T) {
	sheet := &WorkSheet{wb: new(WorkBook), rows: map[uint16]*Row{
		2: {wb: new(WorkBook), info: &rowInfo{Index: 2}},
	}}
	if !sheet.Row(0).IsEmpty() {
		t.Fatal("row missing from the sheet reported cells")
	}
	if !sheet.Row(2).IsEmpty() {
		t.Fatal("row record without cells reported cells")
	}

	filled := &Row{wb: new(WorkBook), info: &rowInfo{Index: 3}, cols: map[uint16]contentHandler{
		0: &NumberCol{Float: 1},
	}}
	if filled.IsEmpty() {
		t.Fatal("row with a cell reported empty")
	}
}

// A column outside the 0..65535 range used to wrap around when converted to
// the uint16 a record stores and read a different cell.
func TestRowColOutsideColumnRange(t *testing.T) {
	row := &Row{wb: new(WorkBook), cols: map[uint16]contentHandler{
		0: &LabelsstCol{Sst: 0},
	}}
	row.wb.sst = []string{"first"}

	for _, i := range []int{-1, 65536, 70000} {
		if got := row.Col(i); got != "" {
			t.Fatalf("Col(%d) = %q, want blank", i, got)
		}
		if got := row.ColExact(i); got != "" {
			t.Fatalf("ColExact(%d) = %q, want blank", i, got)
		}
	}
	if got := row.Col(0); got != "first" {
		t.Fatalf("Col(0) = %q, want first", got)
	}
}
