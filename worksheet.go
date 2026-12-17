package xls

import (
	"bytes"
	"encoding/binary"
	"fmt"
	"io"
	"unicode/utf16"
)

type TWorkSheetVisibility byte

const (
	WorkSheetVisible    TWorkSheetVisibility = 0
	WorkSheetHidden     TWorkSheetVisibility = 1
	WorkSheetVeryHidden TWorkSheetVisibility = 2
)

type boundsheet struct {
	Filepos uint32
	Visible byte
	Type    byte
	Name    byte
}

// WorkSheet in one WorkBook
type WorkSheet struct {
	bs         *boundsheet
	wb         *WorkBook
	Name       string
	Selected   bool
	Visibility TWorkSheetVisibility
	rows       map[uint16]*Row
	// links maps row<<16|col to the hyperlink that covers that cell. A link
	// decorates a cell instead of replacing it, so it is kept apart from the
	// cell value and survives when the cell carries one.
	links map[uint32]*HyperLink
	// MaxRow is the highest row index the sheet holds. Row indexes are zero
	// based, so this is row count - 1 and a full scan is
	// `for i := 0; i <= int(sheet.MaxRow); i++`.
	MaxRow      uint16
	parsed      bool
	rightToLeft bool
	// merged holds the ranges of the cells the sheet merges. Excel stores the
	// value of such a range in its first cell, so the other cells of the range
	// read as blank unless the range is known.
	merged []CellRange
}

// MergedCells returns the ranges of the cells the sheet merges. A merged range
// carries its value in the first cell, so the cells the range covers other
// than that one hold no value of their own.
func (w *WorkSheet) MergedCells() []CellRange {
	return w.merged
}

// MergedRange returns the range of merged cells that covers the given cell,
// and whether the sheet merges it at all.
func (w *WorkSheet) MergedRange(row, col int) (CellRange, bool) {
	if row < 0 || row > 0xFFFF || col < 0 || col > 0xFFFF {
		return CellRange{}, false
	}
	for _, r := range w.merged {
		if int(r.FirstRowB) <= row && row <= int(r.LastRowB) &&
			int(r.FristColB) <= col && col <= int(r.LastColB) {
			return r, true
		}
	}
	return CellRange{}, false
}

// Row returns the row with the given index. A row that holds no cells comes
// back as an empty row whose Col method yields "", so scanning a whole sheet
// never needs a nil check. Use HasRow to tell whether the row exists.
func (w *WorkSheet) Row(i int) *Row {
	if row, ok := w.rows[uint16(i)]; ok {
		row.wb = w.wb
		return row
	}
	return &Row{wb: w.wb, info: &rowInfo{Index: uint16(i)}}
}

// HasRow reports whether the sheet holds a row record for the given index.
func (w *WorkSheet) HasRow(i int) bool {
	_, ok := w.rows[uint16(i)]
	return ok
}

// Hyperlink returns the hyperlink that covers the given cell, or nil when the
// cell carries none. The text a linked cell shows stays the cell value, see
// Row.Col, so the target of the link can be read without hiding that value.
func (w *WorkSheet) Hyperlink(row, col int) *HyperLink {
	if row < 0 || col < 0 || row > 0xFFFF || col > 0xFFFF {
		return nil
	}
	return w.links[uint32(row)<<16|uint32(col)]
}

func (w *WorkSheet) parse(buf io.Reader) {
	w.rows = make(map[uint16]*Row)
	w.links = make(map[uint32]*HyperLink)
	b := new(bof)
	var bof_pre *bof
	var col_pre interface{}
	for {
		if err := binary.Read(buf, binary.LittleEndian, b); err == nil {
			bof_pre, col_pre = w.parseBof(buf, b, bof_pre, col_pre)
			if b.Id == 0xa {
				break
			}
		} else {
			fmt.Println(err)
			break
		}
	}
	w.parsed = true
}

func (w *WorkSheet) parseBof(src io.Reader, b *bof, pre *bof, col_pre interface{}) (*bof, interface{}) {
	var col interface{}
	var bts = make([]byte, b.Size)
	binary.Read(src, binary.LittleEndian, bts)
	buf := bytes.NewReader(bts)
	switch b.Id {
	case 0x0E5: // MERGEDCELLS
		w.addMergedCells(buf, b.Size)
	case 0x23E: // WINDOW2
		var sheetOptions, firstVisibleRow, firstVisibleColumn uint16
		binary.Read(buf, binary.LittleEndian, &sheetOptions)
		binary.Read(buf, binary.LittleEndian, &firstVisibleRow)    // not valuable
		binary.Read(buf, binary.LittleEndian, &firstVisibleColumn) // not valuable
		//buf.Seek(int64(b.Size)-2*3, 1)
		w.rightToLeft = (sheetOptions & 0x40) != 0
		w.Selected = (sheetOptions & 0x400) != 0
	case 0x208: //ROW
		r := new(rowInfo)
		binary.Read(buf, binary.LittleEndian, r)
		w.addRow(r)
	case 0x0BD: //MULRK
		mc := new(MulrkCol)
		size := (b.Size - 6) / 6
		binary.Read(buf, binary.LittleEndian, &mc.Col)
		mc.Xfrks = make([]XfRk, size)
		for i := uint16(0); i < size; i++ {
			binary.Read(buf, binary.LittleEndian, &mc.Xfrks[i])
		}
		binary.Read(buf, binary.LittleEndian, &mc.LastColB)
		col = mc
	case 0x0BE: //MULBLANK
		mc := new(MulBlankCol)
		size := (b.Size - 6) / 2
		binary.Read(buf, binary.LittleEndian, &mc.Col)
		mc.Xfs = make([]uint16, size)
		for i := uint16(0); i < size; i++ {
			binary.Read(buf, binary.LittleEndian, &mc.Xfs[i])
		}
		binary.Read(buf, binary.LittleEndian, &mc.LastColB)
		col = mc
	case 0x203: //NUMBER
		col = new(NumberCol)
		binary.Read(buf, binary.LittleEndian, col)
	case 0x06: //FORMULA
		c := new(FormulaCol)
		binary.Read(buf, binary.LittleEndian, &c.Header)
		c.Bts = make([]byte, b.Size-20)
		binary.Read(buf, binary.LittleEndian, &c.Bts)
		col = c
	case 0x207: //STRING = FORMULA-VALUE is expected right after FORMULA
		if ch, ok := col_pre.(*FormulaCol); ok {
			c := new(FormulaStringCol)
			c.Col = ch.Header.Col
			var cStringLen uint16
			binary.Read(buf, binary.LittleEndian, &cStringLen)
			str, err := w.wb.get_string(buf, cStringLen)
			if nil == err {
				c.RenderedValue = str
			}
			col = c
		}
	case 0x27e: //RK
		col = new(RkCol)
		binary.Read(buf, binary.LittleEndian, col)
	case 0xFD: //LABELSST
		col = new(LabelsstCol)
		binary.Read(buf, binary.LittleEndian, col)
	case 0x204:
		c := new(labelCol)
		binary.Read(buf, binary.LittleEndian, &c.BlankCol)
		var count uint16
		binary.Read(buf, binary.LittleEndian, &count)
		c.Str, _ = w.wb.get_string(buf, count)
		col = c
	case 0x205: //BOOLERR
		col = new(BoolErrCol)
		binary.Read(buf, binary.LittleEndian, col)
	case 0x0D6: //RSTRING, the BIFF5 rich text record
		c := new(RStringCol)
		binary.Read(buf, binary.LittleEndian, &c.Col)
		binary.Read(buf, binary.LittleEndian, &c.Xf)
		var count uint16
		binary.Read(buf, binary.LittleEndian, &count)
		c.Str = readChars(buf, count)
		col = c
	case 0x201: //BLANK
		col = new(BlankCol)
		binary.Read(buf, binary.LittleEndian, col)
	case 0x1b8: //HYPERLINK
		var hy HyperLink
		binary.Read(buf, binary.LittleEndian, &hy.CellRange)
		buf.Seek(20, 1)
		var flag uint32
		binary.Read(buf, binary.LittleEndian, &flag)
		var count uint32

		if flag&0x14 != 0 {
			binary.Read(buf, binary.LittleEndian, &count)
			hy.Description = b.utf16String(buf, count)
		}
		if flag&0x80 != 0 {
			binary.Read(buf, binary.LittleEndian, &count)
			hy.TargetFrame = b.utf16String(buf, count)
		}
		if flag&0x1 != 0 {
			var guid [2]uint64
			binary.Read(buf, binary.BigEndian, &guid)
			if guid[0] == 0xE0C9EA79F9BACE11 && guid[1] == 0x8C8200AA004BA90B { //URL
				hy.IsUrl = true
				binary.Read(buf, binary.LittleEndian, &count)
				hy.Url = b.utf16String(buf, count/2)
			} else if guid[0] == 0x303000000000000 && guid[1] == 0xC000000000000046 { //URL{
				var upCount uint16
				binary.Read(buf, binary.LittleEndian, &upCount)
				binary.Read(buf, binary.LittleEndian, &count)
				if count > maxRecordBytes {
					return b, nil
				}
				bts := make([]byte, count)
				binary.Read(buf, binary.LittleEndian, &bts)
				hy.ShortedFilePath = string(bts)
				buf.Seek(24, 1)
				binary.Read(buf, binary.LittleEndian, &count)
				if count > 0 {
					binary.Read(buf, binary.LittleEndian, &count)
					buf.Seek(2, 1)
					hy.ExtendedFilePath = b.utf16String(buf, count/2+1)
				}
			}
		}
		if flag&0x8 != 0 {
			binary.Read(buf, binary.LittleEndian, &count)
			if count == 0 || count > maxRecordBytes {
				return b, nil
			}
			var bts = make([]uint16, count)
			binary.Read(buf, binary.LittleEndian, &bts)
			runes := utf16.Decode(bts[:len(bts)-1])
			hy.TextMark = string(runes)
		}

		w.addRange(&hy.CellRange, &hy)
	case 0x809:
		buf.Seek(int64(b.Size), 1)
	case 0xa:
	default:
		// log.Printf("Unknow %X,%d\n", b.Id, b.Size)
		buf.Seek(int64(b.Size), 1)
	}
	if col != nil {
		w.add(col)
	}
	return b, col
}

// readChars reads count characters after the length of a BIFF string. The
// grbit byte asks for UTF-16 when its low bit is set and for single byte
// characters otherwise. Runs and phonetic data that follow the characters are
// not part of the value and are left unread.
func readChars(buf io.ReadSeeker, count uint16) string {
	var flags byte
	if err := binary.Read(buf, binary.LittleEndian, &flags); err != nil {
		return ""
	}
	if flags&0x1 != 0 {
		bts := make([]uint16, count)
		if err := binary.Read(buf, binary.LittleEndian, bts); err != nil {
			return ""
		}
		return string(utf16.Decode(bts))
	}
	bts := make([]byte, count)
	if err := binary.Read(buf, binary.LittleEndian, bts); err != nil {
		return ""
	}
	runes := make([]rune, len(bts))
	for i, b := range bts {
		runes[i] = rune(b)
	}
	return string(runes)
}

// addMergedCells reads the ranges of the cells the sheet merges. The record
// holds the number of ranges and then eight bytes per range: the first and
// the last row and the first and the last column of the range.
func (w *WorkSheet) addMergedCells(buf io.ReadSeeker, size uint16) {
	var count uint16
	if err := binary.Read(buf, binary.LittleEndian, &count); err != nil {
		return
	}
	// The count comes from the file, so a broken writer can ask for more
	// ranges than the record holds.
	if count > size/8 {
		count = size / 8
	}
	for i := uint16(0); i < count; i++ {
		var r CellRange
		if err := binary.Read(buf, binary.LittleEndian, &r.FirstRowB); err != nil {
			return
		}
		if err := binary.Read(buf, binary.LittleEndian, &r.LastRowB); err != nil {
			return
		}
		if err := binary.Read(buf, binary.LittleEndian, &r.FristColB); err != nil {
			return
		}
		if err := binary.Read(buf, binary.LittleEndian, &r.LastColB); err != nil {
			return
		}
		w.merged = append(w.merged, r)
	}
}

func (w *WorkSheet) add(content interface{}) {
	if ch, ok := content.(contentHandler); ok {
		if col, ok := content.(Coler); ok {
			w.addCell(col, ch)
		}
	}

}

func (w *WorkSheet) addCell(col Coler, ch contentHandler) {
	w.addContent(col.Row(), ch)
}

func (w *WorkSheet) addRange(rang Ranger, ch contentHandler) {
	link, isLink := ch.(*HyperLink)
	if isLink && w.links == nil {
		w.links = make(map[uint32]*HyperLink)
	}
	for i := rang.FirstRow(); i <= rang.LastRow(); i++ {
		if isLink {
			for j := link.FirstCol(); j <= link.LastCol(); j++ {
				w.links[uint32(i)<<16|uint32(j)] = link
			}
		}
		w.addContent(i, ch)
	}
}

func (w *WorkSheet) addContent(row_num uint16, ch contentHandler) {
	var row *Row
	var ok bool
	if row, ok = w.rows[row_num]; !ok {
		info := new(rowInfo)
		info.Index = row_num
		row = w.addRow(info)
	}
	if _, exists := row.cols[ch.FirstCol()]; exists {
		// A hyperlink record decorates a cell that already carries its value.
		// Keeping the link here would hide that value behind the link text.
		if _, isLink := ch.(*HyperLink); isLink {
			return
		}
	}
	if row.info.Lcell < ch.LastCol() {
		row.info.Lcell = ch.LastCol()
	}
	row.cols[ch.FirstCol()] = ch
}

func (w *WorkSheet) addRow(info *rowInfo) (row *Row) {
	if info.Index > w.MaxRow {
		w.MaxRow = info.Index
	}
	var ok bool
	if row, ok = w.rows[info.Index]; ok {
		row.info = info
	} else {
		row = &Row{info: info, cols: make(map[uint16]contentHandler)}
		w.rows[info.Index] = row
	}
	return
}
