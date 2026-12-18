// Command xls2csv exports the sheets of an .xls workbook as CSV files.
//
// Every sheet becomes one file; a single sheet can also be written to standard
// output. Text is written as UTF-8 by default, with an optional BOM for Excel,
// or as GBK. Numbers and dates are rendered with the same number format engine
// the library uses for Row.Col.
package main

import (
	"errors"
	"flag"
	"fmt"
	"io"
	"os"
)

func main() {
	if err := run(os.Args[1:], os.Stdout, os.Stderr); err != nil {
		fmt.Fprintf(os.Stderr, "xls2csv: %v\n", err)
		os.Exit(1)
	}
}

func run(args []string, stdout, stderr io.Writer) error {
	opt := Options{}
	fs := flag.NewFlagSet("xls2csv", flag.ContinueOnError)
	fs.SetOutput(stderr)
	fs.Usage = func() { usage(stderr) }

	fs.StringVar(&opt.Sheet, "sheet", "", "sheet to export, by name or zero based index (default: every sheet)")
	fs.StringVar(&opt.Out, "out", "", "output directory, a .csv file for one sheet, or - for standard output")
	fs.StringVar(&opt.Encoding, "encoding", "utf-8", "output encoding: utf-8 or gbk")
	fs.BoolVar(&opt.BOM, "bom", false, "start UTF-8 output with a BOM so Excel detects the encoding")
	fs.BoolVar(&opt.SkipEmptyRows, "skip-empty-rows", false, "leave out rows whose every cell is empty")
	fs.BoolVar(&opt.List, "list", false, "print the sheet names and exit")
	fs.StringVar(&opt.Charset, "charset", "", "charset of BIFF5/BIFF7 text without a CODEPAGE record, for example gbk")
	fs.BoolVar(&opt.Quiet, "q", false, "do not report the files that were written")

	if err := fs.Parse(args); err != nil {
		if errors.Is(err, flag.ErrHelp) {
			return nil
		}
		return err
	}
	if fs.NArg() != 1 {
		usage(stderr)
		return errors.New("want exactly one .xls file")
	}
	input := fs.Arg(0)

	if opt.List {
		return ListSheets(input, opt.Charset, stdout)
	}
	_, err := ConvertFile(input, opt, stdout, func(format string, args ...any) {
		fmt.Fprintf(stderr, format, args...)
	})
	return err
}

func usage(w io.Writer) {
	fmt.Fprint(w, `Usage: xls2csv [options] file.xls

Exports the sheets of an .xls workbook as CSV. Every sheet becomes one file
named after the workbook and the sheet; a single sheet can also be written to
standard output. A sheet that holds no cells still produces its file, with no
rows in it.

Numbers and dates are written as the workbook displays them, using the number
format stored in the file. A field is quoted when it holds a comma, a double
quote, a carriage return or a line feed, and inner quotes are doubled. Rows run
from the first to the last row record of the sheet, so an empty row is written
as empty fields unless -skip-empty-rows is given.

Options:
  -sheet name|index   export one sheet instead of all of them
  -out path           directory for the CSV files, a .csv file for a single
                      sheet, or - for standard output
  -encoding name      utf-8 (default) or gbk
  -bom                start UTF-8 output with a BOM so Excel detects the
                      encoding; UTF-8 only
  -skip-empty-rows    drop rows whose cells are all empty
  -charset name       charset of BIFF5/BIFF7 text that carries no CODEPAGE
                      record, for example gbk
  -list               print the sheet names and exit
  -q                  do not report the files that were written

Examples:
  xls2csv book.xls
  xls2csv -sheet 0 -out - book.xls
  xls2csv -sheet Summary -out out/ -bom book.xls
  xls2csv -encoding gbk -out gbk/ book.xls
  xls2csv -list book.xls
`)
}
