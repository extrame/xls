package xls

type rowInfo struct {
	Index    uint16
	Fcell    uint16
	Lcell    uint16
	Height   uint16
	Notused  uint16
	Notused2 uint16
	Flags    uint32
}

//Row the data of one row
type Row struct {
	wb   *WorkBook
	info *rowInfo
	cols map[uint16]contentHandler
}

//Col Get the Nth Col from the Row, if has not, return nil.
//Suggest use Has function to test it.
func (r *Row) Col(i int) string {
	if i < 0 || i > 0xFFFF {
		return ""
	}
	serial := uint16(i)
	if ch, ok := r.cols[serial]; ok {
		// Some records (e.g. an empty MULBLANK run whose last column is before
		// its first) hold no cells at all; that is a blank cell, not a crash.
		if strs := ch.String(r.wb); len(strs) > 0 {
			return strs[0]
		}
		return ""
	}
	for _, v := range r.cols {
		if v.FirstCol() <= serial && v.LastCol() >= serial {
			strs := v.String(r.wb)
			if index := int(serial) - int(v.FirstCol()); index < len(strs) {
				return strs[index]
			}
			return ""
		}
	}
	return ""
}

//ColExact Get the Nth Col from the Row, if has not, return nil.
//For merged cells value is returned for first cell only
func (r *Row) ColExact(i int) string {
	if i < 0 || i > 0xFFFF {
		return ""
	}
	serial := uint16(i)
	if ch, ok := r.cols[serial]; ok {
		if strs := ch.String(r.wb); len(strs) > 0 {
			return strs[0]
		}
	}
	return ""
}

//IsEmpty reports whether the row holds no cells. Both a row that the sheet does
//not contain and a row record without any cell record report true, so a caller
//can skip blank rows with `if sheet.Row(i).IsEmpty() { continue }`. Use HasRow
//when the difference between those two cases matters.
func (r *Row) IsEmpty() bool {
	return len(r.cols) == 0
}

//LastCol Get the last column bound of the row. Writers disagree on whether the
//bound is the index of the last cell or one past it, so scan with
//`for i := row.FirstCol(); i <= row.LastCol(); i++`: when the bound is already
//past the last cell the extra column simply reads as blank.
func (r *Row) LastCol() int {
	return int(r.info.Lcell)
}

//FirstCol Get the index of the first column the row holds.
func (r *Row) FirstCol() int {
	return int(r.info.Fcell)
}

// cellNumber returns the raw numeric value stored in a cell, when the cell
// holds a number.
func (r *Row) cellNumber(i int) (float64, bool) {
	serial := uint16(i)
	ch, ok := r.cols[serial]
	if !ok {
		for _, v := range r.cols {
			if v.FirstCol() <= serial && v.LastCol() >= serial {
				ch = v
				break
			}
		}
		if ch == nil {
			return 0, false
		}
	}
	switch c := ch.(type) {
	case *NumberCol:
		return c.Float, true
	case *numberCell:
		return c.value, true
	case *RkCol:
		return rkNumber(c.Xfrk.Rk)
	case *MulrkCol:
		if index := int(serial) - int(c.FirstCol()); index >= 0 && index < len(c.Xfrks) {
			return rkNumber(c.Xfrks[index].Rk)
		}
	case *FormulaCol:
		return c.cachedNumber()
	}
	return 0, false
}

func rkNumber(rk RK) (float64, bool) {
	i, f, isFloat := rk.number()
	if !isFloat {
		f = float64(i)
	}
	return f, true
}

// Style returns the style of the given column and whether the cell carries one.
// A cell that stores no XF record, such as a hyperlink, has no style.
func (r *Row) Style(i int) (CellStyle, bool) {
	if i < 0 || i > 0xFFFF {
		return CellStyle{}, false
	}
	serial := uint16(i)
	ch, ok := r.cols[serial]
	if !ok {
		for _, v := range r.cols {
			if v.FirstCol() <= serial && v.LastCol() >= serial {
				ch = v
				break
			}
		}
	}
	styled, ok := ch.(styledCell)
	if !ok {
		return CellStyle{}, false
	}
	return r.wb.Style(styled.xfIndex(serial)), true
}
