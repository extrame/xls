package xls

import (
	"bytes"
	"encoding/binary"
	"testing"
)

const (
	testRupBuild = 0x0DBB
	testRupYear  = 0x07CC
	testBfh      = 0x000000C1
	testSfo      = 0x00000600
)

// bofBody builds a BOF record body of the requested length. Real files use
// 4, 8 or 16 bytes: vers+dt, +rupBuild+rupYear, +bfh+sfo.
func bofBody(size int, ver, dt uint16) []byte {
	buf := new(bytes.Buffer)
	binary.Write(buf, binary.LittleEndian, ver)
	binary.Write(buf, binary.LittleEndian, dt)
	if size >= 8 {
		binary.Write(buf, binary.LittleEndian, uint16(testRupBuild))
		binary.Write(buf, binary.LittleEndian, uint16(testRupYear))
	}
	if size >= 16 {
		binary.Write(buf, binary.LittleEndian, uint32(testBfh))
		binary.Write(buf, binary.LittleEndian, uint32(testSfo))
	}
	return buf.Bytes()
}

func parseTestBof(t *testing.T, body []byte, size uint16) *WorkBook {
	t.Helper()
	wb := new(WorkBook)
	wb.Formats = make(map[uint16]*Format)
	wb.parseBof(bytes.NewReader(body), &bof{Id: 0x809, Size: size}, new(bof), 0)
	return wb
}

// A BIFF8 file may carry a BOF record of only 8 bytes. Picking the header by
// version instead of by size leaves Ver zeroed and flips Is5ver on.
func TestBofShortBIFF8Record(t *testing.T) {
	body := bofBody(8, 0x600, 0x0010)
	wb := parseTestBof(t, body, uint16(len(body)))

	if wb.Is5ver {
		t.Fatal("8 byte BIFF8 BOF was misdetected as BIFF5")
	}
	if wb.Type != 0x0010 {
		t.Fatalf("Type = %#x, want 0x10", wb.Type)
	}
	if wb.BuildId != testRupBuild || wb.BuildYear != testRupYear {
		t.Fatalf("BuildId/BuildYear = %#x/%#x, want %#x/%#x",
			wb.BuildId, wb.BuildYear, testRupBuild, testRupYear)
	}
	if wb.FileHistory != 0 || wb.LowestVersion != 0 {
		t.Fatalf("8 byte BOF must not fill the BIFF8 extension, got %#x/%#x",
			wb.FileHistory, wb.LowestVersion)
	}
}

func TestBofFullBIFF8Record(t *testing.T) {
	body := bofBody(16, 0x600, 0x0005)
	wb := parseTestBof(t, body, uint16(len(body)))

	if wb.Is5ver {
		t.Fatal("BIFF8 BOF was misdetected as BIFF5")
	}
	if wb.Type != 0x0005 {
		t.Fatalf("Type = %#x, want 0x5", wb.Type)
	}
	if wb.FileHistory != testBfh || wb.LowestVersion != testSfo {
		t.Fatalf("FileHistory/LowestVersion = %#x/%#x, want %#x/%#x",
			wb.FileHistory, wb.LowestVersion, testBfh, testSfo)
	}
}

func TestBofFourByteRecord(t *testing.T) {
	body := bofBody(4, 0x500, 0x0010)
	wb := parseTestBof(t, body, uint16(len(body)))

	if !wb.Is5ver {
		t.Fatal("BIFF5 BOF was not detected as BIFF5")
	}
	if wb.BuildId != 0 || wb.BuildYear != 0 {
		t.Fatalf("4 byte BOF must not fill any extension, got %#x/%#x", wb.BuildId, wb.BuildYear)
	}
}

func TestBofTruncatedRecord(t *testing.T) {
	// Size claims 8 bytes but only 6 are present: parseBof must return
	// without panicking and without inventing values.
	wb := parseTestBof(t, bofBody(8, 0x600, 0x0010)[:6], 8)

	if wb.Is5ver || wb.Type != 0 || wb.BuildId != 0 {
		t.Fatalf("truncated BOF leaked values: Is5ver=%v Type=%#x BuildId=%#x",
			wb.Is5ver, wb.Type, wb.BuildId)
	}
}

func TestBofUndersizedRecord(t *testing.T) {
	// Shorter than the 4 byte prefix.
	wb := parseTestBof(t, []byte{0x00, 0x06}, 2)

	if wb.Is5ver || wb.Type != 0 {
		t.Fatalf("2 byte BOF leaked values: Is5ver=%v Type=%#x", wb.Is5ver, wb.Type)
	}
}
