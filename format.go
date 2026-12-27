package xls

import (
	"fmt"
	"strconv"
	"strings"
	"time"
	"unicode/utf8"
)

type Format struct {
	Head struct {
		Index uint16
		Size  uint16
	}
	str string
}

// builtinFormats holds the BIFF built-in number formats. Ids 27-36 and 50-58
// are locale dependent date and time formats: a BIFF file stores only the id,
// not the pattern, so the real pattern is decided by the regional settings of
// the application that wrote the file. Those ids are rendered as a neutral date
// instead of a guessed one; a workbook that needs an exact rendering has to
// carry an explicit format (see Formats, ids 164 and above).
var builtinFormats = map[uint16]string{
	0:  "General",
	1:  "0",
	2:  "0.00",
	3:  "#,##0",
	4:  "#,##0.00",
	5:  "$#,##0_);($#,##0)",
	6:  "$#,##0_);[Red]($#,##0)",
	7:  "$#,##0.00_);($#,##0.00)",
	8:  "$#,##0.00_);[Red]($#,##0.00)",
	9:  "0%",
	10: "0.00%",
	11: "0.00E+00",
	12: "# ?/?",
	13: "# ??/??",
	14: "m/d/yy",
	15: "d-mmm-yy",
	16: "d-mmm",
	17: "mmm-yy",
	18: "h:mm AM/PM",
	19: "h:mm:ss AM/PM",
	20: "h:mm",
	21: "h:mm:ss",
	22: "m/d/yy h:mm",
	37: "#,##0_);(#,##0)",
	38: "#,##0_);[Red](#,##0)",
	39: "#,##0.00_);(#,##0.00)",
	40: "#,##0.00_);[Red](#,##0.00)",
	45: "mm:ss",
	46: "[h]:mm:ss",
	47: "mm:ss.0",
	48: "##0.0E+0",
	49: "@",
}

// builtinFormat returns the format string of a built-in format id.
func builtinFormat(id uint16) (string, bool) {
	if str, ok := builtinFormats[id]; ok {
		return str, true
	}
	switch {
	case id >= 27 && id <= 36, id >= 50 && id <= 58:
		// Locale dependent date and time formats. The pattern lives in the
		// regional settings of the writer and is not part of the file, so the
		// value is rendered with a neutral date rather than a guessed locale.
		return "yyyy/m/d", true
	}
	return "", false
}

// formatString returns the number format that belongs to an XF record.
func (wb *WorkBook) formatString(xfIndex uint16) (string, bool) {
	if int(xfIndex) >= len(wb.Xfs) || wb.Xfs[xfIndex] == nil {
		return "", false
	}
	fNo := wb.Xfs[xfIndex].formatNo()
	if format, ok := wb.Formats[fNo]; ok && format != nil && format.str != "" {
		return format.str, true
	}
	return builtinFormat(fNo)
}

// formatValue renders a numeric cell by looking up its format through the XF
// record it uses.
func (wb *WorkBook) formatValue(value float64, xfIndex uint16) string {
	format, ok := wb.formatString(xfIndex)
	if !ok || isGeneralFormat(format) {
		return generalNumber(value)
	}
	if isTimeFormat(format) {
		return formatDateTime(value, timeFromExcelTime(value, wb.dateMode == 1), format)
	}
	return formatNumber(value, format)
}

func isGeneralFormat(format string) bool {
	return format == "" || strings.EqualFold(format, "general")
}

// generalNumber is the plain representation Excel uses for "General".
func generalNumber(value float64) string {
	return strconv.FormatFloat(value, 'f', -1, 64)
}

// isTimeFormat reports whether a format string describes a date or a time. The
// decision is made from the format tokens themselves: literal text, paddings,
// colours and conditions are skipped, so a format such as `0.00_ ` or
// `# ##0.00;[Red]-# ##0.00` stays numeric while `m/d/yy` stays a date.
func isTimeFormat(format string) bool {
	if isGeneralFormat(format) {
		return false
	}
	for i := 0; i < len(format); i++ {
		switch format[i] {
		case '"':
			if j := strings.IndexByte(format[i+1:], '"'); j < 0 {
				return false
			} else {
				i += j + 1
			}
		case '\\', '_', '*':
			i++
		case '[':
			j := strings.IndexByte(format[i:], ']')
			if j < 0 {
				return false
			}
			if isElapsedTime(format[i+1 : i+j]) {
				return true
			}
			i += j
		case 'y', 'Y', 'd', 'D', 'h', 'H', 's', 'S', 'm', 'M':
			return true
		}
	}
	return false
}

// isElapsedTime reports whether a bracketed token is an elapsed time marker
// such as [h], [mm] or [ss].
func isElapsedTime(token string) bool {
	if token == "" {
		return false
	}
	for i := 0; i < len(token); i++ {
		switch token[i] {
		case 'h', 'H', 'm', 'M', 's', 'S':
		default:
			return false
		}
	}
	return true
}

// splitFormatSections splits a format on its top level ';' separators, keeping
// quoted text, escapes and bracketed parts intact.
func splitFormatSections(format string) []string {
	var sections []string
	start := 0
	for i := 0; i < len(format); i++ {
		switch format[i] {
		case '"':
			if j := strings.IndexByte(format[i+1:], '"'); j < 0 {
				i = len(format)
			} else {
				i += j + 1
			}
		case '\\', '_', '*':
			i++
		case '[':
			if j := strings.IndexByte(format[i:], ']'); j < 0 {
				i = len(format)
			} else {
				i += j
			}
		case ';':
			sections = append(sections, format[start:i])
			start = i + 1
		}
	}
	return append(sections, format[start:])
}

// formatNumber renders a value with a numeric format. A format may carry up to
// four sections (positive, negative, zero, text); the section that applies is
// chosen by the sign of the value.
func formatNumber(value float64, format string) string {
	sections := splitFormatSections(format)
	if len(sections) == 0 || (len(sections) == 1 && strings.TrimSpace(sections[0]) == "") {
		return generalNumber(value)
	}

	section := sections[0]
	negative := value < 0
	switch {
	case value < 0:
		if len(sections) > 1 {
			section = sections[1]
		}
	case value == 0:
		if len(sections) > 2 {
			section = sections[2]
		}
	}

	text := renderSection(abs(value), section)
	if negative && len(sections) < 2 {
		text = "-" + text
	}
	return text
}

func abs(value float64) float64 {
	if value < 0 {
		return -value
	}
	return value
}

// renderSection renders one format section around its numeric pattern.
func renderSection(value float64, section string) string {
	var prefix, suffix, pattern strings.Builder
	inPattern := false
	percent := false

	writeText := func(text string) {
		if inPattern {
			suffix.WriteString(text)
		} else {
			prefix.WriteString(text)
		}
	}

	for i := 0; i < len(section); i++ {
		switch c := section[i]; c {
		case '"':
			j := strings.IndexByte(section[i+1:], '"')
			if j < 0 {
				writeText(section[i+1:])
				i = len(section)
			} else {
				writeText(section[i+1 : i+1+j])
				i += j + 1
			}
		case '\\':
			if i+1 < len(section) {
				_, size := utf8.DecodeRuneInString(section[i+1:])
				writeText(section[i+1 : i+1+size])
				i += size
			}
		case '_', '*':
			// Padding hints take one character and are not rendered.
			_, size := utf8.DecodeRuneInString(section[i+1:])
			i += size
		case '[':
			j := strings.IndexByte(section[i:], ']')
			if j < 0 {
				i = len(section)
			} else {
				token := section[i+1 : i+j]
				i += j
				if isElapsedTime(token) {
					inPattern = true
					pattern.WriteString(strings.ToLower(token))
				} else if strings.HasPrefix(token, "$") {
					// `[$€-407]` is a currency symbol and the locale it
					// belongs to; `[$-409]` names only a locale.
					symbol, _, _ := strings.Cut(token[1:], "-")
					writeText(symbol)
				}
			}
		case '#', '0', '?':
			inPattern = true
			pattern.WriteByte(c)
		case '.':
			if inPattern {
				pattern.WriteByte(c)
			} else {
				writeText(".")
			}
		case ',':
			if inPattern {
				pattern.WriteByte(c)
			}
		case '%':
			percent = true
			writeText("%")
		case '@':
			// Text placeholder; a numeric value is written unchanged.
			inPattern = true
		case 'e', 'E':
			if inPattern && i+1 < len(section) && (section[i+1] == '+' || section[i+1] == '-') {
				pattern.WriteByte('E')
				i++
				pattern.WriteByte(section[i])
			} else {
				writeText(string(c))
			}
		default:
			// A literal such as the euro sign takes several bytes.
			_, size := utf8.DecodeRuneInString(section[i:])
			writeText(section[i : i+size])
			i += size - 1
		}
	}

	if percent {
		value *= 100
	}
	return prefix.String() + renderPattern(value, pattern.String()) + suffix.String()
}

// renderPattern renders the numeric part of a section: how many integer and
// decimal digits to show, whether a thousands separator is used and whether
// the value is written in scientific notation.
func renderPattern(value float64, pattern string) string {
	if pattern == "" {
		return generalNumber(value)
	}
	if i := strings.IndexAny(pattern, "Ee"); i >= 0 {
		decimals := 0
		if dot := strings.IndexByte(pattern[:i], '.'); dot >= 0 {
			decimals = len(pattern[dot+1 : i])
		}
		return strconv.FormatFloat(value, 'E', decimals, 64)
	}

	intPattern, decPattern := pattern, ""
	if dot := strings.IndexByte(pattern, '.'); dot >= 0 {
		intPattern, decPattern = pattern[:dot], pattern[dot+1:]
	}

	minInt := strings.Count(intPattern, "0")
	minDec := strings.Count(decPattern, "0")
	maxDec := minDec + strings.Count(decPattern, "#") + strings.Count(decPattern, "?")
	thousands := strings.Contains(intPattern, ",")

	// Round the shortest exact representation rather than asking strconv for a
	// fixed number of digits: strconv rounds halves to even, while Excel rounds
	// them away from zero, so 1234.5 with `0` has to become 1235.
	integer, fraction := roundDecimal(strconv.FormatFloat(value, 'f', -1, 64), maxDec)
	for len(fraction) > minDec && strings.HasSuffix(fraction, "0") {
		fraction = fraction[:len(fraction)-1]
	}
	for len(fraction) < minDec {
		fraction += "0"
	}

	if integer == "0" && minInt == 0 {
		integer = ""
	}
	for len(integer) < minInt {
		integer = "0" + integer
	}
	if thousands {
		integer = groupThousands(integer)
	}
	if fraction == "" {
		return integer
	}
	return integer + "." + fraction
}

// roundDecimal rounds a decimal representation to at most decimals fraction
// digits, half away from zero, the way Excel rounds. The input is the shortest
// exact representation of the value and stays unsigned, so nothing is lost
// before the rounding itself.
func roundDecimal(text string, decimals int) (integer, fraction string) {
	integer, fraction = text, ""
	if dot := strings.IndexByte(text, '.'); dot >= 0 {
		integer, fraction = text[:dot], text[dot+1:]
	}
	if len(fraction) <= decimals {
		return integer, fraction
	}
	roundUp := fraction[decimals] >= '5'
	fraction = fraction[:decimals]
	if !roundUp {
		return integer, fraction
	}
	digits := []byte(integer + fraction)
	carry := true
	for i := len(digits) - 1; i >= 0 && carry; i-- {
		if digits[i] == '9' {
			digits[i] = '0'
		} else {
			digits[i]++
			carry = false
		}
	}
	rounded := string(digits)
	if carry {
		rounded = "1" + rounded
	}
	split := len(rounded) - len(fraction)
	return rounded[:split], rounded[split:]
}

// groupThousands inserts ',' between groups of three digits.
func groupThousands(digits string) string {
	if len(digits) <= 3 {
		return digits
	}
	var b strings.Builder
	first := len(digits) % 3
	if first == 0 {
		first = 3
	}
	b.WriteString(digits[:first])
	for i := first; i < len(digits); i += 3 {
		b.WriteByte(',')
		b.WriteString(digits[i : i+3])
	}
	return b.String()
}

// dateToken is one element of an Excel date/time format.
type dateToken struct {
	kind byte // y year, m month or minute, d day, h hour, s second, a am/pm,
	// f fraction of a second, e elapsed time, l literal text
	text string
	run  int
}

// formatDateTime renders an Excel date/time format. Excel format letters are
// case insensitive and a run of 'm' means minutes when it follows an hour
// token or precedes a second one, so the format is tokenised before rendering.
func formatDateTime(value float64, t time.Time, format string) string {
	// A time format may carry several sections too, as in `h:mm;@`. Only the
	// one that applies to the value is rendered.
	sections := splitFormatSections(format)
	format = sections[0]
	switch {
	case value < 0 && len(sections) > 1:
		format = sections[1]
	case value == 0 && len(sections) > 2:
		format = sections[2]
	}

	tokens := tokenizeDate(format)

	use12Hour := false
	for _, token := range tokens {
		if token.kind == 'a' {
			use12Hour = true
		}
	}

	var b strings.Builder
	for i, token := range tokens {
		switch token.kind {
		case 'l':
			b.WriteString(token.text)
		case 'y':
			if token.run <= 2 {
				b.WriteString(t.Format("06"))
			} else {
				b.WriteString(t.Format("2006"))
			}
		case 'd':
			switch {
			case token.run == 1:
				b.WriteString(strconv.Itoa(t.Day()))
			case token.run == 2:
				b.WriteString(fmt.Sprintf("%02d", t.Day()))
			case token.run == 3:
				b.WriteString(t.Format("Mon"))
			default:
				b.WriteString(t.Format("Monday"))
			}
		case 'h':
			hour := t.Hour()
			if use12Hour {
				hour %= 12
				if hour == 0 {
					hour = 12
				}
			}
			b.WriteString(padNumber(hour, token.run))
		case 's':
			b.WriteString(padNumber(t.Second(), token.run))
		case 'm':
			if isMinuteToken(tokens, i) {
				b.WriteString(padNumber(t.Minute(), token.run))
				break
			}
			switch {
			case token.run == 1:
				b.WriteString(strconv.Itoa(int(t.Month())))
			case token.run == 2:
				b.WriteString(fmt.Sprintf("%02d", int(t.Month())))
			case token.run == 3:
				b.WriteString(t.Format("Jan"))
			default:
				b.WriteString(t.Format("January"))
			}
		case 'a':
			if t.Hour() < 12 {
				b.WriteString("AM")
			} else {
				b.WriteString("PM")
			}
		case 'f':
			digits := token.run
			if digits > 9 {
				digits = 9
			}
			b.WriteString(fmt.Sprintf("%0*d", digits, t.Nanosecond()/pow10(9-digits)))
		case 'e':
			// Elapsed time is measured from the raw serial number, so a cell
			// holding more than 24 hours keeps counting. The serial is rounded
			// to a whole second first, for the same reason the day offset is.
			seconds := int64(excelTimeDuration(value) / time.Second)
			switch token.text {
			case "h":
				b.WriteString(padNumber(int(seconds/3600), token.run))
			case "m":
				b.WriteString(padNumber(int(seconds/60), token.run))
			default:
				b.WriteString(padNumber(int(seconds), token.run))
			}
		}
	}
	return b.String()
}

func padNumber(value, run int) string {
	if run >= 2 {
		return fmt.Sprintf("%02d", value)
	}
	return strconv.Itoa(value)
}

func pow10(n int) int {
	result := 1
	for i := 0; i < n; i++ {
		result *= 10
	}
	return result
}

// isMinuteToken reports whether the 'm' run at index i is a minute rather than
// a month: it is a minute when an hour token precedes it or a second follows.
func isMinuteToken(tokens []dateToken, i int) bool {
	for j := i - 1; j >= 0; j-- {
		switch tokens[j].kind {
		case 'l':
			continue
		case 'h', 'e':
			return true
		default:
			return false
		}
	}
	for j := i + 1; j < len(tokens); j++ {
		switch tokens[j].kind {
		case 'l':
			continue
		case 's':
			return true
		default:
			return false
		}
	}
	return false
}

// tokenizeDate splits an Excel date/time format into its tokens.
func tokenizeDate(format string) []dateToken {
	var tokens []dateToken
	var literal strings.Builder

	flush := func() {
		if literal.Len() > 0 {
			tokens = append(tokens, dateToken{kind: 'l', text: literal.String()})
			literal.Reset()
		}
	}
	emit := func(token dateToken) {
		flush()
		tokens = append(tokens, token)
	}

	for i := 0; i < len(format); i++ {
		switch c := format[i]; c {
		case '"':
			j := strings.IndexByte(format[i+1:], '"')
			if j < 0 {
				literal.WriteString(format[i+1:])
				i = len(format)
			} else {
				literal.WriteString(format[i+1 : i+1+j])
				i += j + 1
			}
		case '\\':
			if i+1 < len(format) {
				i++
				literal.WriteByte(format[i])
			}
		case '_', '*':
			i++
		case '[':
			j := strings.IndexByte(format[i:], ']')
			if j < 0 {
				i = len(format)
			} else {
				token := format[i+1 : i+j]
				i += j
				if isElapsedTime(token) {
					emit(dateToken{kind: 'e', text: strings.ToLower(token[:1]), run: len(token)})
				}
			}
		case 'a', 'A', 'p', 'P':
			rest := strings.ToUpper(format[i:])
			if strings.HasPrefix(rest, "AM/PM") {
				emit(dateToken{kind: 'a'})
				i += len("AM/PM") - 1
			} else if strings.HasPrefix(rest, "A/P") {
				emit(dateToken{kind: 'a'})
				i += len("A/P") - 1
			} else {
				literal.WriteByte(c)
			}
		case 'y', 'Y', 'd', 'D', 'h', 'H', 's', 'S', 'm', 'M':
			kind := byte(strings.ToLower(string(c))[0])
			run := 0
			for i < len(format) && strings.EqualFold(string(format[i]), string(c)) {
				run++
				i++
			}
			i--
			emit(dateToken{kind: kind, run: run})
		case '0', '#', '?':
			// A run of digit placeholders after the seconds is a fraction of a
			// second, as in `mm:ss.0`.
			if i > 0 && format[i-1] == '.' {
				run := 0
				for i < len(format) && (format[i] == '0' || format[i] == '#') {
					run++
					i++
				}
				i--
				emit(dateToken{kind: 'f', run: run})
			} else {
				literal.WriteByte(c)
			}
		default:
			literal.WriteByte(c)
		}
	}
	flush()
	return tokens
}
