package xls

import (
	"encoding/binary"
	"io"
	"unicode/utf16"
)

//the information unit in xls file
type bof struct {
	Id   uint16
	Size uint16
}

//read the utf16 string from reader
// maxRecordBytes bounds lengths read from a record header before they are used
// to size an allocation; a BIFF record never exceeds 8224 bytes.
const maxRecordBytes = 1 << 16

func (b *bof) utf16String(buf io.ReadSeeker, count uint32) string {
	if count == 0 || count > maxRecordBytes {
		return ""
	}
	var bts = make([]uint16, count)
	binary.Read(buf, binary.LittleEndian, &bts)
	runes := utf16.Decode(bts[:len(bts)-1])
	return string(runes)
}

type biffHeader struct {
	Ver     uint16
	Type    uint16
	Id_make uint16
	Year    uint16
	Flags   uint32
	Min_ver uint32
}
