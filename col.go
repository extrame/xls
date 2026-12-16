package xls

import (
	"encoding/binary"
	"fmt"
	"math"
	"strconv"
)

//content type
type contentHandler interface {
	String(*WorkBook) []string
	FirstCol() uint16
	LastCol() uint16
}

type Col struct {
	RowB      uint16
	FirstColB uint16
}

type Coler interface {
	Row() uint16
}

func (c *Col) Row() uint16 {
	return c.RowB
}

func (c *Col) FirstCol() uint16 {
	return c.FirstColB
}

func (c *Col) LastCol() uint16 {
	return c.FirstColB
}

func (c *Col) String(wb *WorkBook) []string {
	return []string{"default"}
}

type XfRk struct {
	Index uint16
	Rk    RK
}

func (xf *XfRk) String(wb *WorkBook) string {
	i, f, isFloat := xf.Rk.number()
	if !isFloat {
		f = float64(i)
	}
	return wb.formatValue(f, xf.Index)
}

type RK uint32

func (rk RK) number() (intNum int64, floatNum float64, isFloat bool) {
	multiplied := rk & 1
	isInt := rk & 2
	val := int32(rk) >> 2
	if isInt == 0 {
		isFloat = true
		floatNum = math.Float64frombits(uint64(val) << 34)
		if multiplied != 0 {
			floatNum = floatNum / 100
		}
		return
	}
	if multiplied != 0 {
		isFloat = true
		floatNum = float64(val) / 100
		return
	}
	return int64(val), 0, false
}

func (rk RK) String() string {
	i, f, isFloat := rk.number()
	if isFloat {
		return strconv.FormatFloat(f, 'f', -1, 64)
	}
	return strconv.FormatInt(i, 10)
}

var ErrIsInt = fmt.Errorf("is int")

func (rk RK) Float() (float64, error) {
	_, f, isFloat := rk.number()
	if !isFloat {
		return 0, ErrIsInt
	}
	return f, nil
}

type MulrkCol struct {
	Col
	Xfrks    []XfRk
	LastColB uint16
}

func (c *MulrkCol) LastCol() uint16 {
	return c.LastColB
}

func (c *MulrkCol) String(wb *WorkBook) []string {
	var res = make([]string, len(c.Xfrks))
	for i := 0; i < len(c.Xfrks); i++ {
		xfrk := c.Xfrks[i]
		res[i] = xfrk.String(wb)
	}
	return res
}

type MulBlankCol struct {
	Col
	Xfs      []uint16
	LastColB uint16
}

func (c *MulBlankCol) LastCol() uint16 {
	return c.LastColB
}

func (c *MulBlankCol) String(wb *WorkBook) []string {
	return make([]string, len(c.Xfs))
}

type NumberCol struct {
	Col
	Index uint16
	Float float64
}

func (c *NumberCol) String(wb *WorkBook) []string {
	return []string{wb.formatValue(c.Float, c.Index)}
}

type FormulaStringCol struct {
	Col
	RenderedValue string
}

func (c *FormulaStringCol) String(wb *WorkBook) []string {
	return []string{c.RenderedValue}
}

//str, err = wb.get_string(buf_item, size)
//wb.sst[offset_pre] = wb.sst[offset_pre] + str

type FormulaCol struct {
	Header struct {
		Col
		IndexXf uint16
		Result  [8]byte
		Flags   uint16
		_       uint32
	}
	Bts []byte
}

// Row returns the row the formula cell lives in.
func (c *FormulaCol) Row() uint16 {
	return c.Header.RowB
}

// FirstCol returns the column of the formula cell.
func (c *FormulaCol) FirstCol() uint16 {
	return c.Header.FirstColB
}

// LastCol returns the column of the formula cell.
func (c *FormulaCol) LastCol() uint16 {
	return c.Header.FirstColB
}

// cachedNumber returns the numeric value Excel last computed for the formula.
func (c *FormulaCol) cachedNumber() (float64, bool) {
	result := c.Header.Result
	if result[6] == 0xFF && result[7] == 0xFF {
		// The value is not a number, it is a type tag followed by its payload.
		return 0, false
	}
	return math.Float64frombits(binary.LittleEndian.Uint64(result[:])), true
}

// Value returns the value the formula cell holds. A formula keeps the value of
// its last evaluation next to its tokens, so reading it does not require
// evaluating the formula.
func (c *FormulaCol) Value(wb *WorkBook) string {
	if value, ok := c.cachedNumber(); ok {
		return wb.formatValue(value, c.Header.IndexXf)
	}
	result := c.Header.Result
	switch result[0] {
	case 0:
		// A string result is stored in the STRING record that follows. The cell
		// is replaced by a FormulaStringCol when that record is reached.
		return ""
	case 1:
		if result[2] != 0 {
			return "TRUE"
		}
		return "FALSE"
	case 2:
		if text, ok := excelErrors[result[2]]; ok {
			return text
		}
		return "#ERR"
	}
	return ""
}

func (c *FormulaCol) String(wb *WorkBook) []string {
	return []string{c.Value(wb)}
}

type RkCol struct {
	Col
	Xfrk XfRk
}

func (c *RkCol) String(wb *WorkBook) []string {
	return []string{c.Xfrk.String(wb)}
}

type LabelsstCol struct {
	Col
	Xf  uint16
	Sst uint32
}

func (c *LabelsstCol) String(wb *WorkBook) []string {
	if int(c.Sst) < len(wb.sst) {
		return []string{wb.sst[int(c.Sst)]}
	}
	return []string{""}
}

// BoolErrCol is one boolean or error cell. BIFF stores both kinds in the same
// record: IsError tells whether Value is a boolean or an error code.
type BoolErrCol struct {
	Col
	Xf      uint16
	Value   byte
	IsError byte
}

// excelErrors maps the BIFF error codes to the text Excel displays.
var excelErrors = map[byte]string{
	0x00: "#NULL!",
	0x07: "#DIV/0!",
	0x0F: "#VALUE!",
	0x17: "#REF!",
	0x1D: "#NAME?",
	0x24: "#NUM!",
	0x2A: "#N/A",
	0x2B: "#GETTING_DATA",
}

func (c *BoolErrCol) String(wb *WorkBook) []string {
	if c.IsError != 0 {
		if text, ok := excelErrors[c.Value]; ok {
			return []string{text}
		}
		return []string{"#ERR"}
	}
	if c.Value != 0 {
		return []string{"TRUE"}
	}
	return []string{"FALSE"}
}

// RStringCol is a BIFF5 rich text cell. Only the characters are kept; the
// formatting runs that follow them are not part of the value.
type RStringCol struct {
	Col
	Xf  uint16
	Str string
}

func (c *RStringCol) String(wb *WorkBook) []string {
	return []string{c.Str}
}

type labelCol struct {
	BlankCol
	Str string
}

func (c *labelCol) String(wb *WorkBook) []string {
	return []string{c.Str}
}

type BlankCol struct {
	Col
	Xf uint16
}

func (c *BlankCol) String(wb *WorkBook) []string {
	return []string{""}
}
