package xls

import "testing"

func TestIsTimeFormat(t *testing.T) {
	cases := []struct {
		format string
		want   bool
	}{
		{"General", false},
		{"0.00_ ", false},
		{"#,##0.00", false},
		{"# ##0.00;[Red]-# ##0.00", false},
		{"0\"руб.\"", false},
		{"0.00E+00", false},
		{"@", false},
		{"#,##0.00 [$€-407]", false},
		{"m/d/yy", true},
		{"DD/MM/YY", true},
		{"h:mm", true},
		{"[h]:mm:ss", true},
		{"yyyy\"年\"m\"月\"d\"日\"", true},
	}
	for _, c := range cases {
		if got := isTimeFormat(c.format); got != c.want {
			t.Errorf("isTimeFormat(%q) = %v, want %v", c.format, got, c.want)
		}
	}
}

func TestFormatNumber(t *testing.T) {
	cases := []struct {
		value  float64
		format string
		want   string
	}{
		{231848476.76, "0.00_ ", "231848476.76"},
		{1234.5, "#,##0.00", "1,234.50"},
		{1234, "#,##0", "1,234"},
		{0.256, "0.00%", "25.60%"},
		{-1234.5, "#,##0.00;[Red](#,##0.00)", "(1,234.50)"},
		{-1234.5, "0.00", "-1234.50"},
		{1234.5, "0\"руб.\"", "1235руб."},
		{0, "0.00", "0.00"},
		{0, "#.##", ""},
		{1234.5, "[$€-407]#,##0.00", "€1,234.50"},
		{-1234.5, "[$€-407]#,##0.00", "-€1,234.50"},
		{-1234.5, `#,##0.00\ [$€-407];[Red]\-#,##0.00\ [$€-407]`, "-1,234.50 €"},
		{1234.5, "[$USD] #,##0", "USD 1,235"},
		{-1234.5, "[$-409]0.00", "-1234.50"},
		{-5551234, "0\" pre-tax\"", "-5551234 pre-tax"},
		{1234.5, "#,##0.00 €", "1,234.50 €"},
		{1234.5, `\¥#,##0`, "¥1,235"},
		{1234.5, `_-* #,##0.00\ _€_-;\-* #,##0.00\ _€_-`, "1,234.50 "},
	}
	for _, c := range cases {
		if got := formatNumber(c.value, c.format); got != c.want {
			t.Errorf("formatNumber(%v, %q) = %q, want %q", c.value, c.format, got, c.want)
		}
	}
}

func TestFormatValue(t *testing.T) {
	// Formats 164 and up are user defined and are resolved through the XF.
	wb := &WorkBook{
		Xfs: make([]st_xf_data, 5),
		Formats: map[uint16]*Format{
			164: {str: `0.00" kg"`},
			165: {str: "General"},
			166: {str: "h:mm;@"},
		},
	}
	wb.Formats[164].Head.Index = 164
	wb.Xfs[0] = &Xf8{Format: 164}
	wb.Xfs[1] = &Xf8{Format: 14}
	wb.Xfs[2] = &Xf8{Format: 165}
	wb.Xfs[3] = &Xf8{Format: 166}

	cases := []struct {
		name  string
		value float64
		xf    uint16
		want  string
	}{
		{"custom number format", 12.345, 0, "12.35 kg"},
		{"built-in date format", 42005, 1, "1/1/15"},
		{"custom General format", 12.345, 2, "12.345"},
		{"time format keeps its text section out", 0.3416666666666667, 3, "8:12"},
		{"missing xf falls back to the plain value", 12.345, 9, "12.345"},
	}
	for _, c := range cases {
		if got := wb.formatValue(c.value, c.xf); got != c.want {
			t.Errorf("%s: formatValue(%v, %d) = %q, want %q", c.name, c.value, c.xf, got, c.want)
		}
	}
}

func TestFormatDateTime(t *testing.T) {
	// 42005 is 2015-01-01 in the 1900 date system.
	// 1985-01-04 13:45:30 stored as a fraction of a day: the value is only
	// approximate, so every field still has to come out exact.
	serial := 31051 + float64(13*3600+45*60+30)/86400
	cases := []struct {
		value  float64
		format string
		want   string
	}{
		{42005, "DD/MM/YY", "01/01/15"},
		{42005, "m/d/yy", "1/1/15"},
		{42005.5, "m/d/yy h:mm", "1/1/15 12:00"},
		{42005, "d-mmm-yy", "1-Jan-15"},
		{42005, "mmm-yy", "Jan-15"},
		{42005, "yyyy\"年\"m\"月\"d\"日\"", "2015年1月1日"},
		{0.75, "h:mm AM/PM", "6:00 PM"},
		{0.75, "h:mm;@", "18:00"},
		{8.16666666666667 / 24, "hh:mm:ss", "08:10:00"},
		{1.5, "[h]:mm:ss", "36:00:00"},
		{serial, "yyyy/m/d", "1985/1/4"},
		{serial, "yyyy-mm-dd", "1985-01-04"},
		{serial, "h:mm:ss", "13:45:30"},
		{serial, "hh:mm", "13:45"},
		{serial, "yyyy-mm-dd hh:mm:ss", "1985-01-04 13:45:30"},
		{serial, "mm:ss.0", "45:30.0"},
		{serial, "[h]:mm:ss", "745237:45:30"},
		// A run of 'm' is a month unless an hour precedes it or a second
		// follows, which is what the dotted day-first formats rely on.
		{42005, "dd.mm.yyyy", "01.01.2015"},
		{42005, "yyyy.mm.dd", "2015.01.01"},
		{42005, "d.m.yy", "1.1.15"},
		{serial, "dd.mm.yyyy hh:mm", "04.01.1985 13:45"},
		{serial, "mm.dd.yy", "01.04.85"},
		{serial, "mmm d, yyyy", "Jan 4, 1985"},
	}
	for _, c := range cases {
		got := formatDateTime(c.value, timeFromExcelTime(c.value, false), c.format)
		if got != c.want {
			t.Errorf("formatDateTime(%v, %q) = %q, want %q", c.value, c.format, got, c.want)
		}
	}
}

// Excel counts a 29th of February 1900 that never existed, so the serials below
// 60 are counted from 1899-12-31 while the later ones start at 1899-12-30.
// Counting every serial from 1899-12-30 put the first two months of 1900 one day
// early.
func TestTimeFromExcelTime1900(t *testing.T) {
	cases := []struct {
		serial float64
		want   string
	}{
		{1, "1900-01-01"},
		{42, "1900-02-11"},
		{59, "1900-02-28"},
		{61, "1900-03-01"},
		{42005, "2015-01-01"},
		{44927, "2023-01-01"},
	}
	for _, c := range cases {
		if got := timeFromExcelTime(c.serial, false).Format("2006-01-02"); got != c.want {
			t.Errorf("timeFromExcelTime(%v) = %s, want %s", c.serial, got, c.want)
		}
	}
	// The 1904 date system has no missing day, so it keeps its own epoch.
	if got := timeFromExcelTime(0, true).Format("2006-01-02"); got != "1904-01-01" {
		t.Errorf("1904 system serial 0 = %s, want 1904-01-01", got)
	}
}

// A time is stored as a fraction of a day and that fraction is approximate:
// truncating it rendered 13:45:30 as 13:45:29. The offset now rounds to the
// microsecond, the smallest unit an Excel time can tell apart.
func TestTimeFromExcelTimeKeepsWholeSeconds(t *testing.T) {
	serial := 31051 + float64(13*3600+45*60+30)/86400
	cases := []struct {
		value float64
		want  string
	}{
		{serial, "1985-01-04 13:45:30"},
		{31051.5, "1985-01-04 12:00:00"},
		{31051.75, "1985-01-04 18:00:00"},
		// The serials below 60 take the other branch, which builds the elapsed
		// time on its own.
		{float64(13*3600+45*60+30) / 86400, "1899-12-31 13:45:30"},
	}
	for _, c := range cases {
		got := timeFromExcelTime(c.value, false).Format("2006-01-02 15:04:05")
		if got != c.want {
			t.Errorf("timeFromExcelTime(%v) = %s, want %s", c.value, got, c.want)
		}
	}
}
