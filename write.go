package xls

import (
	"bytes"
	"encoding/binary"
	"errors"
	"fmt"
	"io"
	"math"
	"sort"

	"github.com/extrame/ole2"
)

// The BIFF8 records the writer emits.
const (
	recBOF              = 0x0809
	recEOF              = 0x000A
	recCodepage         = 0x0042
	recDSF              = 0x0161
	recWindow1          = 0x003D
	recWindow2          = 0x023E
	recDateMode         = 0x0022
	recFont             = 0x0031
	recXF               = 0x00E0
	recStyle            = 0x0293
	recUseSelfs         = 0x0160
	recBoundSheet       = 0x0085
	recSST              = 0x00FC
	recContinue         = 0x003C
	recDimensions       = 0x0200
	recRow              = 0x0208
	recLabelSST         = 0x00FD
	recNumber           = 0x0203
	recDefaultRowHeight = 0x0225
	recWsBool           = 0x0081
)

// maxRecordBody is the longest body Excel expects in one record. A shared
// string table taller than this is split over CONTINUE records.
const maxRecordBody = 8224

// cellXfIndex is the XF a written cell points at. The 16 style XFs come first,
// because that is the layout Excel itself writes and expects.
const cellXfIndex = 16

var (
	// globalsBof opens the workbook stream and sheetBof opens a worksheet.
	globalsBof = []byte{0x00, 0x06, 0x05, 0x00, 0xBB, 0x0D, 0xCC, 0x07,
		0x00, 0x00, 0x00, 0x00, 0x06, 0x00, 0x00, 0x00}
	sheetBof = []byte{0x00, 0x06, 0x10, 0x00, 0xBB, 0x0D, 0xCC, 0x07,
		0x00, 0x00, 0x00, 0x00, 0x06, 0x00, 0x00, 0x00}
	// defaultFont is Arial 10, the font every XF refers to.
	defaultFont = []byte{0xC8, 0x00, 0x00, 0x00, 0xFF, 0x7F, 0x90, 0x01,
		0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x05, 0x00,
		0x41, 0x72, 0x69, 0x61, 0x6C}
	// styleXf is the default style XF; 16 of them are written.
	styleXf = []byte{0x00, 0x00, 0x00, 0x00, 0xF5, 0xFF, 0x20, 0x00, 0x00, 0xF4,
		0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x20}
	// cellXf is the XF a cell carries: locked, general format.
	cellXf = []byte{0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x20, 0x00, 0x00, 0xF8,
		0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x20}
	window1 = []byte{0xE0, 0x01, 0x5A, 0x00, 0xCF, 0x3F, 0x4E, 0x2A,
		0x38, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x58, 0x02}
	window2 = []byte{0xB6, 0x02, 0x00, 0x00, 0x00, 0x00, 0x40, 0x00, 0x00,
		0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00}
)

// NewWorkBook returns an empty workbook. Sheets are added with AddSheet and the
// result is written with WriteTo.
func NewWorkBook() *WorkBook {
	wb := new(WorkBook)
	wb.Formats = make(map[uint16]*Format)
	wb.sheets = make([]*WorkSheet, 0)
	return wb
}

// AddSheet appends a worksheet with the given name.
func (w *WorkBook) AddSheet(name string) (*WorkSheet, error) {
	if len(w.sheets) >= 0xFFFF {
		return nil, errors.New("xls: a workbook holds at most 65535 sheets")
	}
	if err := checkSheetName(name, w.sheets); err != nil {
		return nil, err
	}
	sheet := &WorkSheet{
		wb:     w,
		Name:   name,
		rows:   make(map[uint16]*Row),
		links:  make(map[uint32]*HyperLink),
		parsed: true,
	}
	w.sheets = append(w.sheets, sheet)
	return sheet, nil
}

func checkSheetName(name string, sheets []*WorkSheet) error {
	runes := []rune(name)
	if len(runes) == 0 || len(runes) > 31 {
		return fmt.Errorf("xls: sheet name %q must be 1 to 31 characters", name)
	}
	// Excel refuses these characters in a sheet name, so a workbook carrying
	// them could not be opened even though the record itself is valid.
	if i := indexAny(name, `:/\?*[]`); i >= 0 {
		return fmt.Errorf("xls: sheet name %q contains %q, which Excel does not allow", name, name[i])
	}
	for _, s := range sheets {
		if equalFold(s.Name, name) {
			return fmt.Errorf("xls: sheet name %q is already used", name)
		}
	}
	return nil
}

// indexAny returns the byte index of the first byte of s found in chars, or -1.
func indexAny(s, chars string) int {
	for i := 0; i < len(s); i++ {
		for j := 0; j < len(chars); j++ {
			if s[i] == chars[j] {
				return i
			}
		}
	}
	return -1
}

// equalFold compares names the way Excel does: case insensitively.
func equalFold(a, b string) bool {
	return len(a) == len(b) && bytes.EqualFold([]byte(a), []byte(b))
}

// SetString stores text in a cell. Rows and columns are zero based; a sheet
// holds 65536 rows and 256 columns.
func (w *WorkSheet) SetString(row, col int, value string) error {
	return w.setCell(row, col, &textCell{col: uint16(col), text: value})
}

// SetNumber stores a number in a cell.
func (w *WorkSheet) SetNumber(row, col int, value float64) error {
	return w.setCell(row, col, &numberCell{col: uint16(col), value: value})
}

func (w *WorkSheet) setCell(row, col int, ch contentHandler) error {
	if row < 0 || row > 0xFFFF {
		return fmt.Errorf("xls: row %d is outside 0..65535", row)
	}
	if col < 0 || col > 0xFF {
		return fmt.Errorf("xls: column %d is outside 0..255", col)
	}
	if w.rows == nil {
		w.rows = make(map[uint16]*Row)
	}
	w.addContent(uint16(row), ch)
	return nil
}

// A textCell is a cell the caller wrote. It is a contentHandler so a written
// sheet reads back through Row.Col exactly like a parsed one.
type textCell struct {
	col  uint16
	text string
}

func (c *textCell) String(*WorkBook) []string {
	return []string{c.text}
}

func (c *textCell) FirstCol() uint16 { return c.col }

func (c *textCell) LastCol() uint16 { return c.col }

// A numberCell is a numeric cell the caller wrote.
type numberCell struct {
	col   uint16
	value float64
}

func (c *numberCell) String(*WorkBook) []string {
	return []string{generalNumber(c.value)}
}

func (c *numberCell) FirstCol() uint16 { return c.col }

func (c *numberCell) LastCol() uint16 { return c.col }

// WriteTo writes the workbook as a BIFF8 xls file. Cells that came from a
// parsed workbook are written by value: a cell holding a number stays a number
// and every other cell is written as text. Styles, formulas and hyperlinks are
// not carried over, because the parsed form keeps them in records the writer
// does not rebuild.
func (w *WorkBook) WriteTo(out io.Writer) (int64, error) {
	if len(w.sheets) == 0 {
		return 0, errors.New("xls: a workbook needs at least one sheet")
	}
	book, err := w.build()
	if err != nil {
		return 0, err
	}
	cfb := ole2.NewWriter()
	if err := cfb.CreateStream("Workbook", book); err != nil {
		return 0, err
	}
	return cfb.WriteTo(out)
}

// build assembles the workbook stream: the globals Excel reads first, then one
// stream per sheet. The offsets of the sheets are known only once the size of
// the globals part is fixed, so the part is built before the offsets are
// filled in.
func (w *WorkBook) build() ([]byte, error) {
	sst := newSharedStrings()
	sheets := make([][]byte, len(w.sheets))
	for i, sheet := range w.sheets {
		// A sheet that came from a file is parsed on demand, so its cells are
		// read from the stream before they are written back.
		if sheet.bs != nil {
			w.prepareSheet(sheet)
		}
		stream, err := w.writeSheetStream(sheet, sst)
		if err != nil {
			return nil, err
		}
		sheets[i] = stream
	}

	prefix := w.globalsPrefix()
	sstRecord, err := sst.records()
	if err != nil {
		return nil, err
	}
	bounds := make([][]byte, len(w.sheets))
	total := len(prefix) + len(sstRecord) + 4
	for i, sheet := range w.sheets {
		bounds[i] = boundSheetRecord(sheet.Name)
		total += len(bounds[i])
	}

	var out bytes.Buffer
	out.Write(prefix)
	offset := total
	for i := range bounds {
		binary.LittleEndian.PutUint32(bounds[i][4:], uint32(offset))
		out.Write(bounds[i])
		offset += len(sheets[i])
	}
	out.Write(sstRecord)
	putRecord(&out, recEOF, nil)
	for _, stream := range sheets {
		out.Write(stream)
	}
	return out.Bytes(), nil
}

// globalsPrefix writes the part of the workbook stream that comes before the
// sheet names: the workbook BOF, the codepage, the window, the default font and
// the XF table.
func (w *WorkBook) globalsPrefix() []byte {
	var out bytes.Buffer
	putRecord(&out, recBOF, globalsBof)
	putRecord(&out, recCodepage, []byte{0xB0, 0x04}) // 1200, UTF-16
	putRecord(&out, recDSF, []byte{0x00, 0x00})
	putRecord(&out, recWindow1, window1)
	putRecord(&out, recDateMode, []byte{0x00, 0x00})
	putRecord(&out, recFont, defaultFont)
	for i := 0; i < cellXfIndex; i++ {
		putRecord(&out, recXF, styleXf)
	}
	putRecord(&out, recXF, cellXf)
	putRecord(&out, recStyle, []byte{0x00, 0x80, 0x00, 0xFF})
	putRecord(&out, recUseSelfs, []byte{0x01, 0x00})
	return out.Bytes()
}

// boundSheetRecord names a sheet. The position of its stream is filled in once
// the globals part is complete.
func boundSheetRecord(name string) []byte {
	body := make([]byte, 6)
	body = append(body, unicodeString(name, false)...)
	// The first two bytes after the position are reserved and stay zero.
	var rec bytes.Buffer
	putRecord(&rec, recBoundSheet, body)
	return rec.Bytes()
}

// writeSheetStream writes one worksheet: its bounds, one ROW record per non
// empty row and one record per cell.
func (w *WorkBook) writeSheetStream(sheet *WorkSheet, sst *sharedStrings) ([]byte, error) {
	cells := w.collectCells(sheet, sst)

	var out bytes.Buffer
	putRecord(&out, recBOF, sheetBof)
	putRecord(&out, recDefaultRowHeight, []byte{0x00, 0x00, 0xFF, 0x00})
	putRecord(&out, recWsBool, []byte{0x01, 0x0C})
	putRecord(&out, recDimensions, dimensionsRecord(cells))

	for i := 0; i < len(cells); {
		row := cells[i].row
		end := i
		for end < len(cells) && cells[end].row == row {
			end++
		}
		putRecord(&out, recRow, writeRowRecord(row, cells[i].col, cells[end-1].col))
		for ; i < end; i++ {
			cell := cells[i]
			if cell.isNumber {
				body := make([]byte, 14)
				binary.LittleEndian.PutUint16(body[0:], cell.row)
				binary.LittleEndian.PutUint16(body[2:], cell.col)
				binary.LittleEndian.PutUint16(body[4:], cellXfIndex)
				binary.LittleEndian.PutUint64(body[6:], math.Float64bits(cell.number))
				putRecord(&out, recNumber, body)
				continue
			}
			body := make([]byte, 10)
			binary.LittleEndian.PutUint16(body[0:], cell.row)
			binary.LittleEndian.PutUint16(body[2:], cell.col)
			binary.LittleEndian.PutUint16(body[4:], cellXfIndex)
			binary.LittleEndian.PutUint32(body[6:], cell.sst)
			putRecord(&out, recLabelSST, body)
		}
	}

	putRecord(&out, recWindow2, window2)
	putRecord(&out, recEOF, nil)
	return out.Bytes(), nil
}

// writeCell is one cell on its way to a sheet stream.
type writeCell struct {
	row, col uint16
	text     string
	number   float64
	isNumber bool
	sst      uint32
}

// collectCells gathers the cells of a sheet in row major order. A cell that
// holds a number is written as a number and everything else as text, so a sheet
// read from a file can be written back with its values intact.
func (w *WorkBook) collectCells(sheet *WorkSheet, sst *sharedStrings) []writeCell {
	byPos := make(map[uint32]writeCell)
	for _, row := range sheet.rows {
		for _, ch := range row.cols {
			strs := ch.String(w)
			for i := ch.FirstCol(); ; i++ {
				index := int(i) - int(ch.FirstCol())
				if index >= len(strs) {
					break
				}
				cell := writeCell{row: row.info.Index, col: i}
				if number, ok := row.cellNumber(int(i)); ok {
					cell.number, cell.isNumber = number, true
				} else {
					cell.text = strs[index]
					cell.sst = sst.add(cell.text)
				}
				byPos[uint32(cell.row)<<16|uint32(cell.col)] = cell
				if i == ch.LastCol() {
					break
				}
			}
		}
	}
	cells := make([]writeCell, 0, len(byPos))
	for _, cell := range byPos {
		cells = append(cells, cell)
	}
	sort.Slice(cells, func(a, b int) bool {
		if cells[a].row != cells[b].row {
			return cells[a].row < cells[b].row
		}
		return cells[a].col < cells[b].col
	})
	return cells
}

// dimensionsRecord describes the rectangle the cells occupy. The bounds are
// exclusive, so a single cell at 0,0 spans one row and one column.
func dimensionsRecord(cells []writeCell) []byte {
	body := make([]byte, 14)
	if len(cells) == 0 {
		return body
	}
	firstRow, lastRow := cells[0].row, cells[len(cells)-1].row
	firstCol, lastCol := cells[0].col, cells[0].col
	for _, cell := range cells {
		if cell.col < firstCol {
			firstCol = cell.col
		}
		if cell.col > lastCol {
			lastCol = cell.col
		}
	}
	binary.LittleEndian.PutUint32(body[0:], uint32(firstRow))
	binary.LittleEndian.PutUint32(body[4:], uint32(lastRow)+1)
	binary.LittleEndian.PutUint16(body[8:], firstCol)
	binary.LittleEndian.PutUint16(body[10:], lastCol+1)
	return body
}

// writeRowRecord describes one row that holds cells.
func writeRowRecord(row, firstCol, lastCol uint16) []byte {
	body := make([]byte, 16)
	binary.LittleEndian.PutUint16(body[0:], row)
	binary.LittleEndian.PutUint16(body[2:], firstCol)
	binary.LittleEndian.PutUint16(body[4:], lastCol)
	binary.LittleEndian.PutUint16(body[6:], 0x00FF) // default row height
	binary.LittleEndian.PutUint16(body[12:], 0x0100)
	binary.LittleEndian.PutUint16(body[14:], cellXfIndex)
	return body
}

// putRecord appends one BIFF record: the record id, the body length and the
// body itself.
func putRecord(buf *bytes.Buffer, id uint16, body []byte) {
	var head [4]byte
	binary.LittleEndian.PutUint16(head[0:], id)
	binary.LittleEndian.PutUint16(head[2:], uint16(len(body)))
	buf.Write(head[:])
	buf.Write(body)
}

// unicodeString encodes a string the way a BIFF8 record carries it: the
// character count, a flag byte and the characters, packed into one byte each
// when all of them fit.
func unicodeString(s string, wideCount bool) []byte {
	runes := []rune(s)
	out := make([]byte, 0, len(runes)*2+3)
	if wideCount {
		out = append(out, 0, 0)
		binary.LittleEndian.PutUint16(out, uint16(len(runes)))
	} else {
		out = append(out, byte(len(runes)))
	}
	wide := false
	for _, r := range runes {
		if r > 0xFF {
			wide = true
			break
		}
	}
	if wide {
		out = append(out, 1)
		for _, r := range runes {
			out = binary.LittleEndian.AppendUint16(out, uint16(r))
		}
		return out
	}
	out = append(out, 0)
	for _, r := range runes {
		out = append(out, byte(r))
	}
	return out
}

// sharedStrings collects the text of a workbook and hands out the index a
// LABELSST record stores.
type sharedStrings struct {
	index map[string]uint32
	list  []string
	total int
}

func newSharedStrings() *sharedStrings {
	return &sharedStrings{index: make(map[string]uint32)}
}

func (s *sharedStrings) add(text string) uint32 {
	s.total++
	if index, ok := s.index[text]; ok {
		return index
	}
	index := uint32(len(s.list))
	s.index[text] = index
	s.list = append(s.list, text)
	return index
}

// records writes the shared string table, split over CONTINUE records so no
// record is longer than Excel accepts. Strings are split between records, never
// inside one, which keeps every record readable on its own.
func (s *sharedStrings) records() ([]byte, error) {
	var out bytes.Buffer
	var body bytes.Buffer
	var head [8]byte
	binary.LittleEndian.PutUint32(head[0:], uint32(s.total))
	binary.LittleEndian.PutUint32(head[4:], uint32(len(s.list)))
	body.Write(head[:])

	first := true
	flush := func() {
		if first {
			putRecord(&out, recSST, body.Bytes())
			first = false
		} else {
			putRecord(&out, recContinue, body.Bytes())
		}
		body.Reset()
	}
	for _, text := range s.list {
		encoded := unicodeString(text, true)
		if len(encoded) > maxRecordBody {
			return nil, fmt.Errorf("xls: the string %q is too long to be written", abbrev(text))
		}
		if body.Len()+len(encoded) > maxRecordBody {
			flush()
		}
		body.Write(encoded)
	}
	flush()
	return out.Bytes(), nil
}

// abbrev shortens text for an error message.
func abbrev(text string) string {
	const limit = 32
	if len(text) <= limit {
		return text
	}
	return text[:limit] + "..."
}
