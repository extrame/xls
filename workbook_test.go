package xls

import (
	"bytes"
	"encoding/binary"
	"errors"
	"io"
	"os"
	"testing"

	"golang.org/x/text/encoding/simplifiedchinese"
)

// codepageRecord builds a CODEPAGE record body.
func codepageRecord(codepage uint16) []byte {
	buf := new(bytes.Buffer)
	binary.Write(buf, binary.LittleEndian, codepage)
	if buf.Len() < 2 {
		// CODEPAGE may also be written as a single byte value.
		buf.WriteByte(0)
	}
	return biffRecord(0x42, buf.Bytes())
}

// biff5SheetRecord builds a BOUNDSHEET record whose name is plain 8-bit text,
// which is how BIFF5 and BIFF7 store sheet names.
func biff5SheetRecord(name []byte) []byte {
	buf := new(bytes.Buffer)
	binary.Write(buf, binary.LittleEndian, uint32(0)) // Filepos
	buf.WriteByte(0)                                  // hidden
	buf.WriteByte(0)                                  // sheet
	buf.WriteByte(byte(len(name)))
	buf.Write(name)
	return biffRecord(0x85, buf.Bytes())
}

// biff8SheetRecord builds a BOUNDSHEET record whose name is a BIFF8 character
// string: one flag byte, then Latin-1 bytes when the flag is clear.
func biff8SheetRecord(name []byte) []byte {
	buf := new(bytes.Buffer)
	binary.Write(buf, binary.LittleEndian, uint32(0)) // Filepos
	buf.WriteByte(0)                                  // hidden
	buf.WriteByte(0)                                  // sheet
	buf.WriteByte(byte(len(name)))                    // characters, not bytes
	buf.WriteByte(0)                                  // fHighByte = 0
	buf.Write(name)
	return biffRecord(0x85, buf.Bytes())
}

func mustEncode(t *testing.T, text string) []byte {
	t.Helper()
	out, err := simplifiedchinese.GBK.NewEncoder().Bytes([]byte(text))
	if err != nil {
		t.Fatalf("encode %q as GBK: %v", text, err)
	}
	return out
}

// parseWorkbookStream parses a workbook stream with the given charset argument,
// without going through an OLE2 container.
func parseWorkbookStream(stream []byte, charset string) *WorkBook {
	wb := new(WorkBook)
	wb.Formats = make(map[uint16]*Format)
	wb.charset = charset
	wb.Parse(bytes.NewReader(stream))
	return wb
}

// BIFF5 text carries no encoding marker, so the CODEPAGE record decides how the
// bytes are decoded. Assuming Windows-1251 for every BIFF5 file turned every
// non-Latin-1 name and cell into mojibake.
func TestBiff5TextUsesCodepage(t *testing.T) {
	name := mustEncode(t, "表格")
	stream := bytes.Join([][]byte{
		biffRecord(0x809, bofBody(4, 0x500, 0x0010)),
		codepageRecord(936),
		biff5SheetRecord(name),
		biffRecord(0x0A, nil),
	}, nil)
	wb := parseWorkbookStream(stream, "utf-8")

	if len(wb.sheets) != 1 {
		t.Fatalf("sheets = %d, want 1", len(wb.sheets))
	}
	if got := wb.sheets[0].Name; got != "表格" {
		t.Fatalf("sheet name = %q, want %q", got, "表格")
	}
}

// A BIFF5 file without a CODEPAGE record relies on the charset passed to Open.
func TestBiff5TextUsesCharsetArgument(t *testing.T) {
	name := mustEncode(t, "表格")
	stream := bytes.Join([][]byte{
		biffRecord(0x809, bofBody(4, 0x500, 0x0010)),
		biff5SheetRecord(name),
		biffRecord(0x0A, nil),
	}, nil)

	if got := parseWorkbookStream(stream, "gbk").sheets[0].Name; got != "表格" {
		t.Fatalf("sheet name with gbk charset = %q, want %q", got, "表格")
	}
	// A charset that names no encoding must not disable decoding altogether.
	if got := parseWorkbookStream(stream, "no-such-charset").sheets[0].Name; got == "" {
		t.Fatal("unknown charset blanked the sheet name")
	}
}

// Without a CODEPAGE record and without a usable charset, Windows-1251 stays
// the fallback that earlier versions assumed for every BIFF5 file.
func TestBiff5TextFallsBackToWindows1251(t *testing.T) {
	name := []byte{0xC0, 0xC1} // АБ in Windows-1251
	stream := bytes.Join([][]byte{
		biffRecord(0x809, bofBody(4, 0x500, 0x0010)),
		biff5SheetRecord(name),
		biffRecord(0x0A, nil),
	}, nil)

	if got := parseWorkbookStream(stream, "utf-8").sheets[0].Name; got != "АБ" {
		t.Fatalf("sheet name = %q, want %q", got, "АБ")
	}
}

// BIFF8 marks a string as Latin-1 or UTF-16 in the record itself, so a CODEPAGE
// record must not be applied to it: decoding a Latin-1 byte as GBK would consume
// the following character.
func TestBiff8TextIgnoresCodepage(t *testing.T) {
	stream := bytes.Join([][]byte{
		biffRecord(0x809, bofBody(16, 0x600, 0x0010)),
		codepageRecord(936),
		biff8SheetRecord([]byte("caf\xE9")),
		biffRecord(0x0A, nil),
	}, nil)
	wb := parseWorkbookStream(stream, "utf-8")

	if got := wb.sheets[0].Name; got != "café" {
		t.Fatalf("sheet name = %q, want %q", got, "café")
	}
}

// The phonetic run of a string is skipped by its length, and that length comes
// from the file. A writer can leave a value there that no allocation could ever
// satisfy, which used to take the process down with an out of memory error; the
// run now ends at the end of the record.
func TestGetStringSkipsHugePhoneticRun(t *testing.T) {
	buf := new(bytes.Buffer)
	buf.WriteByte(0x04) // cbExt follows
	binary.Write(buf, binary.LittleEndian, uint32(0xFFFFFF00))
	buf.WriteByte('a')

	wb := new(WorkBook)
	str, err := wb.get_string(bytes.NewReader(buf.Bytes()), 1)
	if str != "a" {
		t.Errorf("string = %q, want a", str)
	}
	if err != io.EOF {
		t.Errorf("err = %v, want io.EOF", err)
	}
	if wb.continue_apsb != 0xFFFFFF00 {
		t.Errorf("continue_apsb = %#x, want 0xffffff00", wb.continue_apsb)
	}
}

// A sheet is read from the file once. ReadAllCells used to call prepareSheet
// unconditionally, so a sheet that GetSheet had already loaded was parsed a
// second time and the peak memory briefly held two copies of every row, which
// is what makes a large workbook hurt.
func TestReadAllCellsUsesParsedSheet(t *testing.T) {
	wb, err := Open("BigTable.xls", "utf-8")
	if err != nil {
		t.Fatalf("open: %v", err)
	}
	defer wb.Close()

	sheet := wb.GetSheet(0)
	if sheet == nil || !sheet.parsed {
		t.Fatal("sheet was not parsed")
	}
	// Dropping the rows reveals whether the following read goes back to the
	// file: a second parse would fill them in again.
	sheet.rows = map[uint16]*Row{}
	if rows := wb.ReadAllCells(10); len(rows) != 0 {
		t.Fatalf("ReadAllCells returned %d rows after the sheet was parsed, want none", len(rows))
	}
}

// A process that reloads a workbook on a timer has to get the file back on
// every run. Close did not exist in the early versions, so each load kept a
// file descriptor and the process ran out of them after a few days.
func TestCloseReleasesFile(t *testing.T) {
	wb, err := Open("Table.xls", "utf-8")
	if err != nil {
		t.Fatalf("open: %v", err)
	}
	file, ok := wb.closer.(*os.File)
	if !ok {
		t.Fatalf("closer = %T, want the opened file", wb.closer)
	}
	if err := wb.Close(); err != nil {
		t.Fatalf("close: %v", err)
	}
	if _, err := file.Stat(); !errors.Is(err, os.ErrClosed) {
		t.Fatalf("file is still open after Close: %v", err)
	}
}

// SheetNames reports the names without reading the sheets, so naming the
// sheets of a large workbook does not pull any of them into memory.
func TestSheetNamesDoesNotParseSheets(t *testing.T) {
	wb, err := Open("Table.xls", "utf-8")
	if err != nil {
		t.Fatalf("open: %v", err)
	}
	defer wb.Close()

	names := wb.SheetNames()
	if len(names) != wb.NumSheets() {
		t.Fatalf("SheetNames returned %d names, want %d", len(names), wb.NumSheets())
	}
	if len(names) == 0 || names[0] == "" {
		t.Fatalf("SheetNames = %v, want the name of the first sheet", names)
	}
	if wb.sheets[0].parsed {
		t.Fatal("SheetNames parsed a sheet, want the names only")
	}
	if sheet := wb.GetSheet(0); sheet == nil || sheet.Name != names[0] {
		t.Fatalf("GetSheet(0) does not match SheetNames[0] = %q", names[0])
	}
}

// OpenReader does not own the reader, so Close leaves it to the caller.
func TestCloseOfOpenReaderKeepsReaderOpen(t *testing.T) {
	file, err := os.Open("Table.xls")
	if err != nil {
		t.Fatalf("open: %v", err)
	}
	defer file.Close()

	wb, err := OpenReader(file, "utf-8")
	if err != nil {
		t.Fatalf("open reader: %v", err)
	}
	if err := wb.Close(); err != nil {
		t.Fatalf("close: %v", err)
	}
	if _, err := file.Stat(); err != nil {
		t.Fatalf("reader was closed by the workbook: %v", err)
	}
}
