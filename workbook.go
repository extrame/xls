package xls

import (
	"bytes"
	"encoding/binary"
	"io"
	"strings"
	"unicode/utf16"

	"golang.org/x/text/encoding"
	"golang.org/x/text/encoding/charmap"
	"golang.org/x/text/encoding/htmlindex"
	"golang.org/x/text/encoding/japanese"
	"golang.org/x/text/encoding/korean"
	"golang.org/x/text/encoding/simplifiedchinese"
	"golang.org/x/text/encoding/traditionalchinese"
)

// maxSstEntries bounds the shared-string table so a corrupt count cannot
// exhaust memory. 4M unique strings is far beyond any real workbook.
const maxSstEntries = 1 << 22

// xls workbook type
type WorkBook struct {
	Is5ver   bool
	Type     uint16
	Codepage uint16
	// BOF record details; the 8 byte form only fills BuildId/BuildYear.
	BuildId       uint16
	BuildYear     uint16
	FileHistory   uint32
	LowestVersion uint32
	Xfs           []st_xf_data
	Fonts         []Font
	Formats       map[uint16]*Format
	//All the sheets from the workbook
	sheets         []*WorkSheet
	Author         string
	rs             io.ReadSeeker
	closer         io.Closer
	sst            []string
	continue_utf16 uint16
	continue_rich  uint16
	continue_apsb  uint32
	dateMode       uint16
	// charset is the value passed to Open. It only affects the 8-bit text of
	// BIFF5/BIFF7 workbooks, which carries no encoding marker of its own.
	charset string
}

// read workbook from ole2 file
func newWorkBookFromOle2(rs io.ReadSeeker, charset string) *WorkBook {
	wb := new(WorkBook)
	wb.Formats = make(map[uint16]*Format)
	// wb.bts = bts
	wb.rs = rs
	wb.charset = charset
	wb.sheets = make([]*WorkSheet, 0)
	wb.Parse(rs)
	return wb
}

func (w *WorkBook) Parse(buf io.ReadSeeker) {
	b := new(bof)
	bof_pre := new(bof)
	// buf := bytes.NewReader(bts)
	offset := 0
	for {
		if err := binary.Read(buf, binary.LittleEndian, b); err == nil {
			bof_pre, b, offset = w.parseBof(buf, b, bof_pre, offset)
		} else {
			break
		}
	}
}

func (w *WorkBook) addXf(xf st_xf_data) {
	w.Xfs = append(w.Xfs, xf)
}

func (w *WorkBook) addFont(font *FontInfo, buf io.ReadSeeker) {
	name, _ := w.get_string(buf, uint16(font.NameB))
	w.Fonts = append(w.Fonts, Font{Info: font, Name: name})
}

func (w *WorkBook) addFormat(format *Format) {
	if w.Formats == nil {
		w.Formats = make(map[uint16]*Format)
	}
	w.Formats[format.Head.Index] = format
}

func (wb *WorkBook) parseBof(buf io.ReadSeeker, b *bof, pre *bof, offset_pre int) (after *bof, after_using *bof, offset int) {
	after = b
	after_using = pre
	var bts = make([]byte, b.Size)
	if _, err := io.ReadFull(buf, bts); err != nil {
		return
	}
	buf_item := bytes.NewReader(bts)
	switch b.Id {
	case 0x809:
		// BOF: only the 4 byte prefix is guaranteed. Real files carry 4, 8
		// or 16 bytes here, so the extension is chosen by record size rather
		// than by version - BIFF8 files with an 8 byte BOF do exist.
		if b.Size < 4 {
			break
		}
		var prefix bofPrefix
		if err := binary.Read(buf_item, binary.LittleEndian, &prefix); err != nil {
			break
		}
		wb.Type = prefix.Type
		if prefix.Ver != 0x600 {
			wb.Is5ver = true
		}
		if b.Size >= 8 {
			var ext bofExt8
			if err := binary.Read(buf_item, binary.LittleEndian, &ext); err != nil {
				break
			}
			wb.BuildId, wb.BuildYear = ext.BuildId, ext.BuildYear
		}
		if b.Size >= 16 {
			var ext bofExt16
			if err := binary.Read(buf_item, binary.LittleEndian, &ext); err != nil {
				break
			}
			wb.FileHistory, wb.LowestVersion = ext.FileHistory, ext.LowestVersion
		}
	case 0x042: // CODEPAGE
		binary.Read(buf_item, binary.LittleEndian, &wb.Codepage)
	case 0x3c: // CONTINUE
		// Consumed by the SST branch below, which walks the whole table in one
		// go. A stray CONTINUE carries no meaning on its own.
	case 0xfc: // SST, followed by its CONTINUE records
		chunks := [][]byte{bts}
		for {
			var next bof
			if err := binary.Read(buf, binary.LittleEndian, &next); err != nil {
				break
			}
			if next.Id != 0x3c {
				// Not part of the table: put the header back for the main loop.
				if _, err := buf.Seek(-int64(binary.Size(next)), io.SeekCurrent); err != nil {
					break
				}
				break
			}
			cont := make([]byte, next.Size)
			if _, err := io.ReadFull(buf, cont); err != nil {
				break
			}
			chunks = append(chunks, cont)
		}
		wb.sst = parseSST(chunks)
		after_using = b
	case 0x85: // boundsheet
		var bs = new(boundsheet)
		binary.Read(buf_item, binary.LittleEndian, bs)
		// different for BIFF5 and BIFF8
		wb.addSheet(bs, buf_item)
	case 0x0e0: // XF
		if wb.Is5ver {
			xf := new(Xf5)
			binary.Read(buf_item, binary.LittleEndian, xf)
			wb.addXf(xf)
		} else {
			xf := new(Xf8)
			binary.Read(buf_item, binary.LittleEndian, xf)
			wb.addXf(xf)
		}
	case 0x031: // FONT
		f := new(FontInfo)
		binary.Read(buf_item, binary.LittleEndian, f)
		wb.addFont(f, buf_item)
	case 0x41E: //FORMAT
		font := new(Format)
		binary.Read(buf_item, binary.LittleEndian, &font.Head)
		font.str, _ = wb.get_string(buf_item, font.Head.Size)
		wb.addFormat(font)
	case 0x22: //DATEMODE
		binary.Read(buf_item, binary.LittleEndian, &wb.dateMode)
	}
	return
}

// codepageEncoding returns the encoding named by a CODEPAGE record, or nil when
// the value names no encoding this package can decode. Only the 8-bit text of
// BIFF5/BIFF7 workbooks depends on it: BIFF8 stores every character as UTF-16
// or as Latin-1, so a codepage would only be misapplied there.
func codepageEncoding(codepage uint16) encoding.Encoding {
	switch codepage {
	case 437:
		return charmap.CodePage437
	case 850:
		return charmap.CodePage850
	case 852:
		return charmap.CodePage852
	case 855:
		return charmap.CodePage855
	case 858:
		return charmap.CodePage858
	case 860:
		return charmap.CodePage860
	case 862:
		return charmap.CodePage862
	case 863:
		return charmap.CodePage863
	case 865:
		return charmap.CodePage865
	case 866:
		return charmap.CodePage866
	case 874:
		return charmap.Windows874
	case 932:
		return japanese.ShiftJIS
	case 936:
		return simplifiedchinese.GBK
	case 949:
		return korean.EUCKR
	case 950:
		return traditionalchinese.Big5
	case 1250:
		return charmap.Windows1250
	case 1251:
		return charmap.Windows1251
	case 1252:
		return charmap.Windows1252
	case 1253:
		return charmap.Windows1253
	case 1254:
		return charmap.Windows1254
	case 1255:
		return charmap.Windows1255
	case 1256:
		return charmap.Windows1256
	case 1257:
		return charmap.Windows1257
	case 1258:
		return charmap.Windows1258
	}
	return nil
}

// charsetEncoding resolves the charset argument of Open. UTF-8 is ignored on
// purpose: 8-bit workbook text is never UTF-8, so decoding it as such would
// replace every non-ASCII byte with U+FFFD.
func charsetEncoding(charset string) encoding.Encoding {
	name := strings.ToLower(strings.TrimSpace(charset))
	if name == "" || name == "utf-8" || name == "utf8" {
		return nil
	}
	enc, err := htmlindex.Get(name)
	if err != nil || enc == nil {
		return nil
	}
	return enc
}

// stringEncoding returns the encoding of the 8-bit strings in the workbook. The
// CODEPAGE record wins because it describes the bytes that were written; the
// charset argument covers files without the record, and Windows-1251 stays the
// fallback that earlier versions assumed unconditionally.
func (w *WorkBook) stringEncoding() encoding.Encoding {
	if enc := codepageEncoding(w.Codepage); enc != nil {
		return enc
	}
	if enc := charsetEncoding(w.charset); enc != nil {
		return enc
	}
	return charmap.Windows1251
}

// decodeBytes turns 8-bit workbook text into a Go string.
func (w *WorkBook) decodeBytes(bts []byte) string {
	decoded, err := w.stringEncoding().NewDecoder().Bytes(bts)
	if err != nil {
		return string(bts)
	}
	return string(decoded)
}

// skipBytes drops size bytes from the stream without keeping them in memory.
// The size of the rich text and phonetic runs comes from the file, and a broken
// writer can put any 32 bit value in that field: reading the run through a fixed
// buffer ends at the end of the record instead of asking for gigabytes at once.
func skipBytes(buf io.Reader, size int64) error {
	if size <= 0 {
		return nil
	}
	if _, err := io.CopyN(io.Discard, buf, size); err != nil {
		return io.EOF
	}
	return nil
}

func (w *WorkBook) get_string(buf io.ReadSeeker, size uint16) (res string, err error) {
	if w.Is5ver {
		var bts = make([]byte, size)
		_, err = buf.Read(bts)
		res = w.decodeBytes(bts)
		//res = string(bts)
	} else {
		var richtext_num = uint16(0)
		var phonetic_size = uint32(0)
		var flag byte
		err = binary.Read(buf, binary.LittleEndian, &flag)
		if flag&0x8 != 0 {
			err = binary.Read(buf, binary.LittleEndian, &richtext_num)
		} else if w.continue_rich > 0 {
			richtext_num = w.continue_rich
			w.continue_rich = 0
		}
		if flag&0x4 != 0 {
			err = binary.Read(buf, binary.LittleEndian, &phonetic_size)
		} else if w.continue_apsb > 0 {
			phonetic_size = w.continue_apsb
			w.continue_apsb = 0
		}
		if flag&0x1 != 0 {
			var bts = make([]uint16, size)
			var i = uint16(0)
			for ; i < size && err == nil; i++ {
				err = binary.Read(buf, binary.LittleEndian, &bts[i])
			}

			// when eof found, we dont want to append last element
			var runes []rune
			if err == io.EOF {
				i = i - 1
			}
			runes = utf16.Decode(bts[:i])

			res = string(runes)
			if i < size {
				w.continue_utf16 = size - i
			}

		} else {
			var bts = make([]byte, size)
			var n int
			n, err = buf.Read(bts)
			if uint16(n) < size {
				w.continue_utf16 = size - uint16(n)
				err = io.EOF
			}

			var bts1 = make([]uint16, n)
			for k, v := range bts[:n] {
				bts1[k] = uint16(v)
			}
			runes := utf16.Decode(bts1)
			res = string(runes)
		}
		if richtext_num > 0 {
			var seek_size int64
			if w.Is5ver {
				seek_size = int64(2 * richtext_num)
			} else {
				seek_size = int64(4 * richtext_num)
			}
			if err = skipBytes(buf, seek_size); err == io.EOF {
				w.continue_rich = richtext_num
			}
		}
		if phonetic_size > 0 {
			if err = skipBytes(buf, int64(phonetic_size)); err == io.EOF {
				w.continue_apsb = phonetic_size
			}
		}
	}
	return
}

func (w *WorkBook) addSheet(sheet *boundsheet, buf io.ReadSeeker) {
	name, _ := w.get_string(buf, uint16(sheet.Name))
	w.sheets = append(w.sheets, &WorkSheet{bs: sheet, Name: name, wb: w, Visibility: TWorkSheetVisibility(sheet.Visible)})
}

// sheetLimit returns the offset where the next sheet starts, or 0 when no
// sheet follows the given position.
func (w *WorkBook) sheetLimit(pos uint32) int64 {
	var limit uint32
	for _, s := range w.sheets {
		next := s.bs.Filepos
		if next > pos && (limit == 0 || next < limit) {
			limit = next
		}
	}
	return int64(limit)
}

// reading a sheet from the compress file to memory, you should call this before you try to get anything from sheet
func (w *WorkBook) prepareSheet(sheet *WorkSheet) {
	// Parsing twice would build a second copy of every row while the first one
	// is still referenced, so a sheet that is already in memory is left alone.
	if sheet.parsed {
		return
	}
	w.rs.Seek(int64(sheet.bs.Filepos), 0)
	var buf io.Reader = w.rs
	// A sheet ends where the next one begins. Limiting the reader keeps a sheet
	// whose end record is missing or damaged from reading its neighbours'
	// records, which used to mix the data of one sheet into another.
	if limit := w.sheetLimit(sheet.bs.Filepos); limit > 0 {
		buf = io.LimitReader(w.rs, limit-int64(sheet.bs.Filepos))
	}
	sheet.parse(buf)
}

// Get one sheet by its number
func (w *WorkBook) GetSheet(num int) *WorkSheet {
	if num < len(w.sheets) {
		s := w.sheets[num]
		w.prepareSheet(s)
		return s
	} else {
		return nil
	}
}

// Get the number of all sheets, look into example
func (w *WorkBook) NumSheets() int {
	return len(w.sheets)
}

// SheetNames returns the name of every sheet, in workbook order. Unlike
// GetSheet it does not read the sheets, so naming the sheets of a large
// workbook stays cheap and no sheet is pulled into memory.
func (w *WorkBook) SheetNames() []string {
	names := make([]string, len(w.sheets))
	for i, sheet := range w.sheets {
		names[i] = sheet.Name
	}
	return names
}

// helper function to read all cells from file
// Notice: the max value is the limit of the max capacity of lines.
// Warning: the helper function will need big memeory if file is large.
func (w *WorkBook) ReadAllCells(max int) (res [][]string) {
	res = make([][]string, 0)
	for _, sheet := range w.sheets {
		if len(res) < max {
			max = max - len(res)
			w.prepareSheet(sheet)
			if len(sheet.rows) != 0 {
				leng := int(sheet.MaxRow) + 1
				if max < leng {
					leng = max
				}
				temp := make([][]string, leng)
				for k, row := range sheet.rows {
					data := make([]string, 0)
					if len(row.cols) > 0 {
						for _, col := range row.cols {
							if uint16(len(data)) <= col.LastCol() {
								data = append(data, make([]string, col.LastCol()-uint16(len(data))+1)...)
							}
							str := col.String(w)
							// A cell run may produce fewer strings than the range
							// it declares, so the copy is bounded by both.
							span := col.LastCol() - col.FirstCol() + 1
							if n := uint16(len(str)); span > n {
								span = n
							}
							for i := uint16(0); i < span; i++ {
								data[col.FirstCol()+i] = str[i]
							}
						}
						if leng > int(k) {
							temp[k] = data
						}
					}
				}
				res = append(res, temp...)
			}
		}
	}
	return
}

// Close releases the file opened by Open. It is a no-op for OpenReader.
func (w *WorkBook) Close() error {
	if w == nil || w.closer == nil {
		return nil
	}
	return w.closer.Close()
}
