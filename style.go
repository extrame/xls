package xls

// styledCell is a cell that points at the XF record which holds its formatting.
// Records that cover several columns resolve the XF record by column, single
// cell records ignore the column argument.
type styledCell interface {
	xfIndex(col uint16) uint16
}

func (c *NumberCol) xfIndex(uint16) uint16 { return c.Index }

func (c *RkCol) xfIndex(uint16) uint16 { return c.Xfrk.Index }

func (c *MulrkCol) xfIndex(col uint16) uint16 {
	if index := int(col) - int(c.FirstCol()); index >= 0 && index < len(c.Xfrks) {
		return c.Xfrks[index].Index
	}
	return 0
}

func (c *MulBlankCol) xfIndex(col uint16) uint16 {
	if index := int(col) - int(c.FirstCol()); index >= 0 && index < len(c.Xfs) {
		return c.Xfs[index]
	}
	return 0
}

func (c *LabelsstCol) xfIndex(uint16) uint16 { return c.Xf }

func (c *RStringCol) xfIndex(uint16) uint16 { return c.Xf }

func (c *BoolErrCol) xfIndex(uint16) uint16 { return c.Xf }

func (c *FormulaCol) xfIndex(uint16) uint16 { return c.Header.IndexXf }

func (c *BlankCol) xfIndex(uint16) uint16 { return c.Xf }

// CellStyle is the formatting a cell points at. A cell stores an index into the
// XF records of the workbook, and the XF record names the number format and the
// font of the cell; the value of the cell is rendered with that format by Col.
type CellStyle struct {
	// Index is the XF record the cell points at.
	Index uint16
	// Format is the number format pattern, such as "0.00" or "yyyy/m/d", and
	// "General" when the cell uses no specific format. It is empty when the
	// workbook holds no XF record for Index.
	Format string
	// Font is the font of the cell, nil when the workbook holds no font for the
	// index the XF record names.
	Font *Font
	// The rest of the XF record. Alignment and rotation exist in BIFF8 only, so
	// they stay zero for a BIFF5 workbook.
	Align    byte
	Rotation byte
	Ident    byte
	Usedattr byte
}

// Style returns the formatting stored in the XF record at index. An index that
// the workbook does not hold gives the zero style, whose Format is empty.
func (w *WorkBook) Style(index uint16) CellStyle {
	style := CellStyle{Index: index}
	if int(index) >= len(w.Xfs) || w.Xfs[index] == nil {
		return style
	}
	xf := w.Xfs[index]
	if format, ok := w.formatString(index); ok {
		style.Format = format
	}
	if x, ok := xf.(*Xf8); ok {
		style.Align, style.Rotation = x.Align, x.Rotation
		style.Ident, style.Usedattr = x.Ident, x.Usedattr
	}
	if holder, ok := xf.(fontHolder); ok {
		if font := int(holder.fontIndex()); font < len(w.Fonts) {
			style.Font = &w.Fonts[font]
		}
	}
	return style
}
