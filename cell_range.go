package xls

// range type of multi rows
type Ranger interface {
	FirstRow() uint16
	LastRow() uint16
}

// range type of multi cells in multi rows
type CellRange struct {
	FirstRowB uint16
	LastRowB  uint16
	FristColB uint16
	LastColB  uint16
}

func (c *CellRange) FirstRow() uint16 {
	return c.FirstRowB
}

func (c *CellRange) LastRow() uint16 {
	return c.LastRowB
}

func (c *CellRange) FirstCol() uint16 {
	return c.FristColB
}

func (c *CellRange) LastCol() uint16 {
	return c.LastColB
}

// hyperlink type's content
type HyperLink struct {
	CellRange
	Description      string
	TextMark         string
	TargetFrame      string
	Url              string
	ShortedFilePath  string
	ExtendedFilePath string
	IsUrl            bool
}

// String returns the text a linked cell shows. A link decorates a cell that
// usually carries its own value, and that value wins in addContent, so this text
// matters only when the record is all the sheet holds for the cell. The target
// of the link is read from WorkSheet.Hyperlink instead of being appended here.
func (h *HyperLink) String(wb *WorkBook) []string {
	var str string
	if h.Description != "" {
		str = h.Description
	} else if h.IsUrl {
		str = h.Url
	} else if h.ExtendedFilePath != "" {
		str = h.ExtendedFilePath
	} else {
		str = h.ShortedFilePath
	}
	res := make([]string, h.LastColB-h.FristColB+1)
	for i := range res {
		res[i] = str
	}
	return res
}
