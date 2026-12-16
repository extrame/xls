package xls

import (
	"bytes"
	"encoding/binary"
	"testing"
)

func sstHeader(total, unique uint32) []byte {
	buf := new(bytes.Buffer)
	binary.Write(buf, binary.LittleEndian, total)
	binary.Write(buf, binary.LittleEndian, unique)
	return buf.Bytes()
}

// sstEntry builds one XLUnicodeRichExtendedString. Padding for the rich runs
// and the phonetic block is appended so that following entries stay aligned.
func sstEntry(s string, high bool, cRun uint16, cbExt uint32) []byte {
	buf := new(bytes.Buffer)
	var flags byte
	if high {
		flags |= 0x01
	}
	if cRun > 0 {
		flags |= 0x08
	}
	if cbExt > 0 {
		flags |= 0x04
	}
	binary.Write(buf, binary.LittleEndian, uint16(len([]rune(s))))
	buf.WriteByte(flags)
	if cRun > 0 {
		binary.Write(buf, binary.LittleEndian, cRun)
	}
	if cbExt > 0 {
		binary.Write(buf, binary.LittleEndian, cbExt)
	}
	if high {
		for _, r := range s {
			binary.Write(buf, binary.LittleEndian, uint16(r))
		}
	} else {
		for _, r := range s {
			buf.WriteByte(byte(r))
		}
	}
	buf.Write(make([]byte, int(cRun)*4+int(cbExt)))
	return buf.Bytes()
}

func TestParseSSTSingleRecord(t *testing.T) {
	payload := sstHeader(2, 2)
	payload = append(payload, sstEntry("Hello", false, 0, 0)...)
	payload = append(payload, sstEntry("世界", true, 0, 0)...)

	got := parseSST([][]byte{payload})
	want := []string{"Hello", "世界"}
	if len(got) != len(want) {
		t.Fatalf("got %d entries (%q), want %d", len(got), got, len(want))
	}
	for i := range want {
		if got[i] != want[i] {
			t.Fatalf("entry %d = %q, want %q", i, got[i], want[i])
		}
	}
}

// A string may end exactly at a record boundary and continue in the next
// record, whose first byte then selects a new encoding.
func TestParseSSTStringSplitAcrossRecords(t *testing.T) {
	first := sstHeader(1, 1)
	first = append(first, []byte{0x04, 0x00, 0x00}...) // cch=4, compressed
	first = append(first, 'A', 'B')                    // two chars, then the record ends

	second := new(bytes.Buffer)
	second.WriteByte(0x01) // fHighByte: the rest is UTF-16
	binary.Write(second, binary.LittleEndian, uint16('C'))
	binary.Write(second, binary.LittleEndian, uint16('D'))

	got := parseSST([][]byte{first, second.Bytes()})
	if len(got) != 1 || got[0] != "ABCD" {
		t.Fatalf("got %q, want [ABCD]", got)
	}
}

// The table may span more than two records; every CONTINUE must be walked.
func TestParseSSTManyContinuations(t *testing.T) {
	chunks := [][]byte{
		sstHeader(2, 2),
		append(sstEntry("first", false, 0, 0), []byte{0x06, 0x00, 0x00}...), // next entry header + cch
		{0x00, 's', 'e'},             // the record starts with a fresh flag byte
		{0x00, 'c', 'o'},             // every continuation inside the characters carries one
		{0x01, 'n', 0x00, 'd', 0x00}, // new flag, UTF-16 tail
	}
	got := parseSST(chunks)
	if len(got) != 2 || got[0] != "first" || got[1] != "second" {
		t.Fatalf("got %q, want [first second]", got)
	}
}

// Rich-text runs and phonetic blocks must be skipped by length, otherwise the
// next string is read from a wrong offset.
func TestParseSSTSkipsRichAndPhonetic(t *testing.T) {
	payload := sstHeader(2, 2)
	payload = append(payload, sstEntry("AB", false, 2, 6)...)
	payload = append(payload, sstEntry("Z", false, 0, 0)...)

	got := parseSST([][]byte{payload})
	if len(got) != 2 || got[0] != "AB" || got[1] != "Z" {
		t.Fatalf("got %q, want [AB Z]", got)
	}
}

// A truncated table keeps what was decoded instead of blanking every entry.
func TestParseSSTTruncated(t *testing.T) {
	payload := sstHeader(3, 3)
	payload = append(payload, sstEntry("ok", false, 0, 0)...)
	payload = append(payload, 0x05, 0x00, 0x00, 'x') // cch=5 but only one char present

	got := parseSST([][]byte{payload})
	if len(got) != 1 || got[0] != "ok" {
		t.Fatalf("got %q, want [ok]", got)
	}
}

func TestParseSSTCorruptCount(t *testing.T) {
	payload := sstHeader(1<<20, 1<<31) // absurd unique count
	if got := parseSST([][]byte{payload}); got != nil {
		t.Fatalf("got %d entries, want nil", len(got))
	}
}

func writeRecord(buf *bytes.Buffer, id uint16, payload []byte) {
	binary.Write(buf, binary.LittleEndian, bof{Id: id, Size: uint16(len(payload))})
	buf.Write(payload)
}

// parseBof must consume every CONTINUE record of the SST and hand the first
// following record back to the main loop untouched.
func TestParseBofWalksSSTContinuations(t *testing.T) {
	// cch=4 with the characters starting in the first CONTINUE record.
	sst := sstHeader(1, 1)
	sst = append(sst, 0x04, 0x00, 0x00)
	cont1 := []byte{0x00, 'A', 'B'}
	cont2 := []byte{0x01, 'C', 0x00, 'D', 0x00}
	next := []byte{0xde, 0xad, 0xbe, 0xef}

	var stream bytes.Buffer
	stream.Write(sst)
	writeRecord(&stream, 0x3c, cont1)
	writeRecord(&stream, 0x3c, cont2)
	writeRecord(&stream, 0x0a, next)

	wb := new(WorkBook)
	wb.Formats = make(map[uint16]*Format)
	r := bytes.NewReader(stream.Bytes())
	wb.parseBof(r, &bof{Id: 0xfc, Size: uint16(len(sst))}, new(bof), 0)

	if len(wb.sst) != 1 || wb.sst[0] != "ABCD" {
		t.Fatalf("sst = %q, want [ABCD]", wb.sst)
	}
	var hdr bof
	if err := binary.Read(r, binary.LittleEndian, &hdr); err != nil {
		t.Fatalf("next record header unreadable: %v", err)
	}
	if hdr.Id != 0x0a || hdr.Size != uint16(len(next)) {
		t.Fatalf("next header = %#x/%d, want 0xa/%d", hdr.Id, hdr.Size, len(next))
	}
}

// The phonetic run of a string is skipped by the length stored in the file, and
// that length is a 32 bit field. A writer that leaves a value there which the
// table cannot hold must not turn into an allocation of that size: the run ends
// at the end of the table and the string is dropped like any other truncated
// entry.
func TestParseSSTHugePhoneticRun(t *testing.T) {
	buf := new(bytes.Buffer)
	buf.Write(sstHeader(1, 1))
	binary.Write(buf, binary.LittleEndian, uint16(1)) // cch
	buf.WriteByte(0x04)                               // cbExt follows
	binary.Write(buf, binary.LittleEndian, uint32(0xFFFFFF00))
	buf.WriteByte('a')

	got := parseSST([][]byte{buf.Bytes()})
	if len(got) != 0 {
		t.Fatalf("sst = %q, want the table to end at the truncated entry", got)
	}
}
