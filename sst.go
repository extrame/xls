package xls

import (
	"encoding/binary"
	"errors"
	"unicode/utf16"
)

// errSSTTruncated reports a shared string table that ends before its declared
// entry count, which is what truncated or corrupt files look like.
var errSSTTruncated = errors.New("xls: truncated shared string table")

// sstStream walks the SST record together with all of its CONTINUE records as
// a single byte stream. Excel splits a large table at arbitrary points: a
// string's character data may continue in the next record, and when it does,
// the first byte of that record is a fresh fHighByte flag that can switch the
// encoding in the middle of the string.
type sstStream struct {
	chunks [][]byte
	ci     int
	off    int
}

func newSSTStream(chunks [][]byte) *sstStream {
	return &sstStream{chunks: chunks}
}

// rest reports how many bytes are left in the current chunk.
func (s *sstStream) rest() int {
	if s.ci >= len(s.chunks) {
		return 0
	}
	return len(s.chunks[s.ci]) - s.off
}

// next advances to the following chunk and reports whether one exists.
func (s *sstStream) next() bool {
	for s.ci+1 < len(s.chunks) {
		s.ci++
		s.off = 0
		if len(s.chunks[s.ci]) > 0 {
			return true
		}
	}
	return false
}

// readRaw reads n bytes, crossing chunk boundaries when needed. Header fields
// are not preceded by an encoding flag when they straddle a boundary, so this
// never consumes one.
func (s *sstStream) readRaw(n int) ([]byte, error) {
	if n <= 0 {
		return nil, nil
	}
	// The count comes from the file, so a broken writer can ask for more bytes
	// than the table holds. Cap the allocation at what is actually there to keep
	// a bad count from reserving gigabytes before the read fails.
	capacity := n
	if rest := s.remaining(); capacity > rest {
		capacity = rest
	}
	out := make([]byte, 0, capacity)
	for len(out) < n {
		if s.rest() == 0 && !s.next() {
			return out, errSSTTruncated
		}
		k := n - len(out)
		if avail := s.rest(); k > avail {
			k = avail
		}
		out = append(out, s.chunks[s.ci][s.off:s.off+k]...)
		s.off += k
	}
	return out, nil
}

// remaining reports how many bytes are left in the whole table.
func (s *sstStream) remaining() int {
	total := s.rest()
	for i := s.ci + 1; i < len(s.chunks); i++ {
		total += len(s.chunks[i])
	}
	return total
}

func (s *sstStream) readByte() (byte, error) {
	b, err := s.readRaw(1)
	if err != nil {
		return 0, err
	}
	return b[0], nil
}

func (s *sstStream) readUint16() (uint16, error) {
	b, err := s.readRaw(2)
	if err != nil {
		return 0, err
	}
	return binary.LittleEndian.Uint16(b), nil
}

func (s *sstStream) readUint32() (uint32, error) {
	b, err := s.readRaw(4)
	if err != nil {
		return 0, err
	}
	return binary.LittleEndian.Uint32(b), nil
}

// skip drops n bytes without copying them: the run lengths come from the file
// and a broken writer can put a 32 bit value in the phonetic field, which must
// not turn into an allocation of that size.
func (s *sstStream) skip(n int64) error {
	for n > 0 {
		if s.rest() == 0 && !s.next() {
			return errSSTTruncated
		}
		k := n
		if avail := int64(s.rest()); k > avail {
			k = avail
		}
		s.off += int(k)
		n -= k
	}
	return nil
}

// readChars decodes cch characters using the given encoding. When the record
// ends mid-string the next chunk starts with a new fHighByte flag, which may
// change the width of the remaining characters.
func (s *sstStream) readChars(cch int, high bool) ([]rune, error) {
	out := make([]rune, 0, cch)
	var pending uint16
	emit := func(u uint16) {
		if pending != 0 {
			out = append(out, utf16.DecodeRune(rune(pending), rune(u)))
			pending = 0
			return
		}
		if u >= 0xD800 && u <= 0xDBFF {
			pending = u
			return
		}
		out = append(out, rune(u))
	}
	for cch > 0 {
		if s.rest() == 0 {
			if !s.next() {
				return out, errSSTTruncated
			}
			flag, err := s.readByte()
			if err != nil {
				return out, err
			}
			high = flag&0x01 != 0
			continue
		}
		bpc := 1
		if high {
			bpc = 2
		}
		n := s.rest() / bpc
		if n == 0 {
			// A lone byte cannot hold a UTF-16 unit; drop it and move on.
			s.off = len(s.chunks[s.ci])
			continue
		}
		if n > cch {
			n = cch
		}
		chunk := s.chunks[s.ci]
		if high {
			for i := 0; i < n; i++ {
				emit(binary.LittleEndian.Uint16(chunk[s.off:]))
				s.off += 2
			}
		} else {
			for i := 0; i < n; i++ {
				emit(uint16(chunk[s.off]))
				s.off++
			}
		}
		cch -= n
	}
	return out, nil
}

// readString decodes one XLUnicodeRichExtendedString.
func (s *sstStream) readString() (string, error) {
	cch, err := s.readUint16()
	if err != nil {
		return "", err
	}
	flags, err := s.readByte()
	if err != nil {
		return "", err
	}
	var cRun uint16
	var cbExt uint32
	if flags&0x08 != 0 {
		if cRun, err = s.readUint16(); err != nil {
			return "", err
		}
	}
	if flags&0x04 != 0 {
		if cbExt, err = s.readUint32(); err != nil {
			return "", err
		}
	}
	runes, err := s.readChars(int(cch), flags&0x01 != 0)
	if err != nil {
		return string(runes), err
	}
	// Formatting runs and phonetic data trail the characters; skipping them by
	// length is what keeps the next string aligned.
	if err := s.skip(int64(cRun)*4 + int64(cbExt)); err != nil {
		return string(runes), err
	}
	return string(runes), nil
}

// parseSST decodes the table from the SST payload followed by the payloads of
// its CONTINUE records. A truncated table keeps the entries decoded so far
// instead of silently blanking the rest of the workbook.
func parseSST(chunks [][]byte) []string {
	s := newSSTStream(chunks)
	if _, err := s.readUint32(); err != nil { // cstTotal
		return nil
	}
	unique, err := s.readUint32()
	if err != nil || unique > maxSstEntries {
		return nil
	}
	capHint := int(unique)
	if capHint > 1<<16 {
		// A corrupt count must not turn into a large allocation up front.
		capHint = 1 << 16
	}
	out := make([]string, 0, capHint)
	for i := uint32(0); i < unique; i++ {
		str, err := s.readString()
		if err != nil {
			break
		}
		out = append(out, str)
	}
	return out
}
