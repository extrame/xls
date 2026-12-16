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
	}
	for _, c := range cases {
		got := formatDateTime(c.value, timeFromExcelTime(c.value, false), c.format)
		if got != c.want {
			t.Errorf("formatDateTime(%v, %q) = %q, want %q", c.value, c.format, got, c.want)
		}
	}
}
