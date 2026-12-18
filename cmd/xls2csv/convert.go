package main

import (
	"bufio"
	"errors"
	"fmt"
	"io"
	"os"
	"path/filepath"
	"strconv"
	"strings"

	"github.com/extrame/xls"
	xencoding "golang.org/x/text/encoding"
	"golang.org/x/text/encoding/simplifiedchinese"
)

// Options holds the settings of one conversion run.
type Options struct {
	// Sheet selects one sheet by name or by zero based index. Empty means every
	// sheet of the workbook.
	Sheet string
	// Out is the output directory, a .csv file for a single sheet, or "-" for
	// standard output. Empty writes next to the input file.
	Out string
	// Encoding names the output encoding: "utf-8" (default) or "gbk".
	Encoding string
	// BOM prefixes UTF-8 output with a byte order mark.
	BOM bool
	// SkipEmptyRows leaves out rows whose every cell is empty.
	SkipEmptyRows bool
	// List prints the sheet names instead of converting.
	List bool
	// Charset is the charset argument of xls.Open, used for BIFF5/BIFF7 text
	// that carries no CODEPAGE record.
	Charset string
	// Quiet suppresses the per-file report.
	Quiet bool
}

// Output reports one written CSV file. Path is "-" for standard output.
type Output struct {
	Path    string
	Sheet   string
	Rows    int
	Columns int
}

// csvBufferSize bounds how much CSV text is buffered before it reaches the
// destination, so memory stays flat however long a sheet is.
const csvBufferSize = 64 * 1024

var utf8BOM = []byte{0xEF, 0xBB, 0xBF}

// ListSheets writes the name of every sheet, one per line, prefixed with its
// zero based index. Nothing but the workbook globals is read.
func ListSheets(input, charset string, dst io.Writer) error {
	wb, err := xls.Open(input, charset)
	if err != nil {
		return fmt.Errorf("open %s: %w", input, err)
	}
	defer wb.Close()

	for i, name := range wb.SheetNames() {
		if _, err := fmt.Fprintf(dst, "%d\t%s\n", i, name); err != nil {
			return err
		}
	}
	return nil
}

// ConvertFile writes the selected sheets of input as CSV. Each sheet is read
// and written on its own, so one sheet is in memory at a time and the output
// of a sheet is streamed in bounded buffers instead of being assembled first.
// logf, when not nil, receives one line per written file.
func ConvertFile(input string, opt Options, stdout io.Writer, logf func(string, ...any)) ([]Output, error) {
	enc, err := outputEncoder(opt.Encoding, opt.BOM)
	if err != nil {
		return nil, err
	}

	wb, err := xls.Open(input, opt.Charset)
	if err != nil {
		return nil, fmt.Errorf("open %s: %w", input, err)
	}
	defer wb.Close()

	names := wb.SheetNames()
	selected, err := selectSheets(names, opt.Sheet)
	if err != nil {
		return nil, err
	}

	toStdout := opt.Out == "-"
	if toStdout && len(selected) != 1 {
		return nil, fmt.Errorf("-out - writes one sheet, but %d were selected; use -sheet to pick one", len(selected))
	}

	used := make(map[string]bool, len(selected))
	outputs := make([]Output, 0, len(selected))
	for _, index := range selected {
		sheet := wb.GetSheet(index)
		if sheet == nil {
			return nil, fmt.Errorf("read sheet %d (%s)", index, names[index])
		}

		var (
			dst     io.Writer
			path    string
			closeFn func() error
		)
		if toStdout {
			path = "-"
			dst = stdout
		} else {
			path, err = outputPath(input, sheet.Name, opt, len(selected) == 1, used)
			if err != nil {
				return nil, err
			}
			file, err := os.Create(path)
			if err != nil {
				return nil, fmt.Errorf("create %s: %w", path, err)
			}
			dst = file
			closeFn = file.Close
		}

		rows, columns, err := writeSheet(dst, sheet, enc, opt)
		if closeFn != nil {
			if closeErr := closeFn(); err == nil {
				err = closeErr
			}
		}
		if err != nil {
			return nil, fmt.Errorf("write %s: %w", path, err)
		}

		outputs = append(outputs, Output{Path: path, Sheet: sheet.Name, Rows: rows, Columns: columns})
		if logf != nil && !opt.Quiet {
			logf("wrote %s (%d rows, %d columns)\n", path, rows, columns)
		}
	}
	return outputs, nil
}

// selectSheets turns the -sheet argument into sheet indexes. A name that
// matches a sheet exactly wins over reading the argument as an index.
func selectSheets(names []string, want string) ([]int, error) {
	if want == "" {
		if len(names) == 0 {
			return nil, errors.New("the workbook holds no sheets")
		}
		indexes := make([]int, len(names))
		for i := range names {
			indexes[i] = i
		}
		return indexes, nil
	}
	for i, name := range names {
		if name == want {
			return []int{i}, nil
		}
	}
	if index, err := strconv.Atoi(want); err == nil {
		if index >= 0 && index < len(names) {
			return []int{index}, nil
		}
		return nil, fmt.Errorf("sheet index %d is outside 0..%d", index, len(names)-1)
	}
	return nil, fmt.Errorf("sheet %q not found; the workbook holds %s", want, sheetList(names))
}

func sheetList(names []string) string {
	listed := make([]string, len(names))
	for i, name := range names {
		listed[i] = fmt.Sprintf("%d: %s", i, name)
	}
	return strings.Join(listed, ", ")
}

// outputEncoder returns the encoder of the requested output encoding, or nil
// for plain UTF-8. A BOM is only meaningful in UTF-8, so asking for one in
// another encoding is an error rather than a silent no-op.
func outputEncoder(name string, bom bool) (*xencoding.Encoder, error) {
	switch strings.ToLower(strings.TrimSpace(name)) {
	case "", "utf-8", "utf8":
		return nil, nil
	case "gbk":
		if bom {
			return nil, errors.New("-bom is only defined for UTF-8 output; drop it or use -encoding utf-8")
		}
		// Characters GBK cannot hold are written as its substitute character
		// instead of failing the whole export over one cell.
		return xencoding.ReplaceUnsupported(simplifiedchinese.GBK.NewEncoder()), nil
	case "gb18030":
		if bom {
			return nil, errors.New("-bom is only defined for UTF-8 output; drop it or use -encoding utf-8")
		}
		return xencoding.ReplaceUnsupported(simplifiedchinese.GB18030.NewEncoder()), nil
	default:
		return nil, fmt.Errorf("unknown output encoding %q: use utf-8 or gbk", name)
	}
}

// writeSheet writes one sheet as CSV and reports how many rows and columns it
// holds. A sheet with no row records writes no rows at all; the BOM, when
// asked for, is still written so the file has the requested encoding.
func writeSheet(dst io.Writer, sheet *xls.WorkSheet, enc *xencoding.Encoder, opt Options) (rows, columns int, err error) {
	lastRow := int(sheet.MaxRow)
	if !sheet.HasRow(0) && lastRow == 0 {
		// MaxRow defaults to 0, so a sheet without a single row record would
		// otherwise look like a sheet holding one blank row.
		lastRow = -1
	}

	// The width of the sheet is the widest row bound. Scanning the parsed rows
	// is cheap and keeps every line at the same column count.
	maxCol := -1
	for r := 0; r <= lastRow; r++ {
		if last := sheet.Row(r).LastCol(); last > maxCol {
			maxCol = last
		}
	}

	buffered := bufio.NewWriterSize(dst, csvBufferSize)
	line := lineWriter{w: buffered, enc: enc}
	if opt.BOM {
		if _, err := buffered.Write(utf8BOM); err != nil {
			return 0, 0, err
		}
	}

	if lastRow >= 0 && maxCol >= 0 {
		columns = maxCol + 1
		fields := make([]string, columns)
		for r := 0; r <= lastRow; r++ {
			row := sheet.Row(r)
			empty := true
			for c := 0; c < columns; c++ {
				fields[c] = row.Col(c)
				if fields[c] != "" {
					empty = false
				}
			}
			if empty && opt.SkipEmptyRows {
				continue
			}
			if err := line.writeLine(csvLine(fields)); err != nil {
				return rows, columns, err
			}
			rows++
		}
	}

	if err := buffered.Flush(); err != nil {
		return rows, columns, err
	}
	return rows, columns, nil
}

// lineWriter encodes one CSV line at a time and writes it out. Encoding per
// line bounds the extra memory to the longest row and keeps any encoder state
// from leaking between lines.
type lineWriter struct {
	w   io.Writer
	enc *xencoding.Encoder
}

func (l *lineWriter) writeLine(line string) error {
	encoded := []byte(line)
	if l.enc != nil {
		l.enc.Reset()
		var err error
		encoded, err = l.enc.Bytes(encoded)
		if err != nil {
			return err
		}
	}
	_, err := l.w.Write(encoded)
	return err
}

// csvLine renders one CSV record, including its trailing line feed. A field is
// quoted when it holds the delimiter, a double quote, a carriage return or a
// line feed, and inner quotes are doubled. A single empty field is written as
// "", because an empty line would read back as no record at all.
func csvLine(fields []string) string {
	var line strings.Builder
	single := len(fields) == 1
	for i, field := range fields {
		if i > 0 {
			line.WriteByte(',')
		}
		if quoteField(field, single) {
			line.WriteByte('"')
			line.WriteString(strings.ReplaceAll(field, `"`, `""`))
			line.WriteByte('"')
		} else {
			line.WriteString(field)
		}
	}
	line.WriteByte('\n')
	return line.String()
}

func quoteField(field string, single bool) bool {
	if single && field == "" {
		return true
	}
	return strings.ContainsAny(field, ",\"\r\n")
}

// outputPath names the CSV file of one sheet. A single sheet may be written to
// an explicit .csv file; otherwise the file is named after the workbook and the
// sheet inside the output directory.
func outputPath(input, sheetName string, opt Options, single bool, used map[string]bool) (string, error) {
	base := strings.TrimSuffix(filepath.Base(input), filepath.Ext(input))
	filename := base + "_" + safeSheetName(sheetName)

	dir := filepath.Dir(input)
	if opt.Out != "" {
		if single && isFilePath(opt.Out) {
			if parent := filepath.Dir(opt.Out); parent != "." {
				if err := os.MkdirAll(parent, 0o755); err != nil {
					return "", fmt.Errorf("create output directory %s: %w", parent, err)
				}
			}
			return opt.Out, nil
		}
		dir = opt.Out
	}
	if err := os.MkdirAll(dir, 0o755); err != nil {
		return "", fmt.Errorf("create output directory %s: %w", dir, err)
	}

	path := filepath.Join(dir, filename+".csv")
	// Two sheets that differ only in a character a file name cannot hold would
	// otherwise write over each other.
	for i := 2; used[strings.ToLower(path)]; i++ {
		path = filepath.Join(dir, fmt.Sprintf("%s-%d.csv", filename, i))
	}
	used[strings.ToLower(path)] = true
	return path, nil
}

// isFilePath reports whether the -out argument names a file rather than a
// directory: an existing file, or a new path with a .csv suffix.
func isFilePath(out string) bool {
	if info, err := os.Stat(out); err == nil {
		return !info.IsDir()
	}
	return strings.EqualFold(filepath.Ext(out), ".csv")
}

// safeSheetName turns a sheet name into a file name: characters that a file
// system or Windows refuses become underscores, and leading or trailing spaces
// and dots are dropped.
func safeSheetName(name string) string {
	var cleaned strings.Builder
	for _, r := range name {
		switch {
		case r < 0x20 || r == 0x7f, strings.ContainsRune(`<>:"/\|?*`, r):
			cleaned.WriteRune('_')
		default:
			cleaned.WriteRune(r)
		}
	}
	name = strings.Trim(cleaned.String(), " .")
	if name == "" || name == "." || name == ".." {
		return "sheet"
	}
	return name
}
