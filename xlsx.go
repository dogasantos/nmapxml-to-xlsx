package main

import (
	"archive/zip"
	"bufio"
	"fmt"
	"io"
	"strconv"
	"strings"
	"unicode/utf8"
)

// Limits of the xlsx format. Excel refuses to open files that exceed them.
const (
	maxRows      = 1 << 20
	maxCellUnits = 32767 // UTF-16 code units
	truncated    = " [truncated]"
)

type cell struct {
	value any // string, int, date or nil
	style style
}

type row struct {
	cells  []cell
	height float64 // points, 0 fits the text
}

type link struct{ cell, sheet string }

type column struct {
	title string
	width float64
}

type sheet struct {
	name    string
	columns []column
	rows    []row
	tab     string   // tab color, AARRGGBB
	filter  bool     // header row, frozen and filterable
	frozen  int      // columns kept in view when scrolling sideways
	merges  []string // merged ranges
	charts  []chart
	links   []link // jumps to other sheets
}

func (s *sheet) add(st style, values ...any) {
	cells := make([]cell, len(values))
	for i, v := range values {
		cells[i] = cell{v, st}
	}
	s.rows = append(s.rows, row{cells: cells})
}

func (s *sheet) last() *row { return &s.rows[len(s.rows)-1] }

// split breaks a sheet that has more rows than Excel accepts.
func (s sheet) split(limit int) []sheet {
	parts := []sheet{s}
	for n := 2; len(parts[len(parts)-1].rows) > limit; n++ {
		last := &parts[len(parts)-1]
		next := s
		next.name, next.rows = fmt.Sprintf("%s (%d)", s.name, n), last.rows[limit:]
		last.rows = last.rows[:limit]
		parts = append(parts, next)
	}
	return parts
}

// writeWorkbook streams the sheets into an xlsx file.
func writeWorkbook(w io.Writer, sheets []sheet) error {
	var parts []sheet
	for _, s := range sheets {
		parts = append(parts, s.split(maxRows-1)...)
	}

	zw := zip.NewWriter(w)
	var types, rels, list, names strings.Builder
	charts := 0
	for i, s := range parts {
		n := i + 1
		fmt.Fprintf(&types, `<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`, n)
		fmt.Fprintf(&rels, `<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>`, n, n)
		fmt.Fprintf(&list, `<sheet name="%s" sheetId="%d" r:id="rId%d"/>`, s.name, n, n)
		if len(s.charts) > 0 {
			fmt.Fprintf(&types, `<Override PartName="/xl/drawings/drawing%d.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`, n)
		}
		for range s.charts {
			charts++
			fmt.Fprintf(&types, `<Override PartName="/xl/charts/chart%d.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`, charts)
		}
		if s.filter {
			fmt.Fprintf(&names, `<definedName name="_xlnm._FilterDatabase" localSheetId="%d" hidden="1">'%s'!$A$1:$%s$%d</definedName>`, i, s.name, columnName(len(s.columns)-1), len(s.rows)+1)
			fmt.Fprintf(&names, `<definedName name="_xlnm.Print_Titles" localSheetId="%d">'%s'!$1:$1</definedName>`, i, s.name)
		}
	}
	definedNames := ""
	if names.Len() > 0 {
		definedNames = "<definedNames>" + names.String() + "</definedNames>"
	}
	for _, f := range [][2]string{
		{"[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` + types.String() + `</Types>`},
		{"_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>` + list.String() + `</sheets>` + definedNames + `</workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + rels.String() + fmt.Sprintf(`<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`, len(parts)+1)},
		{"xl/styles.xml", stylesXML()},
	} {
		part, err := zw.Create(f[0])
		if err != nil {
			return err
		}
		if _, err := io.WriteString(part, xmlHeader+f[1]); err != nil {
			return err
		}
	}
	for i, s := range parts {
		part, err := zw.Create(fmt.Sprintf("xl/worksheets/sheet%d.xml", i+1))
		if err != nil {
			return err
		}
		if err := s.write(part, i == 0); err != nil {
			return err
		}
	}
	if err := writeCharts(zw, parts); err != nil {
		return err
	}
	return zw.Close()
}

// writeCharts adds the drawing of each sheet that has one, its charts and the
// relationships that tie them together.
func writeCharts(zw *zip.Writer, sheets []sheet) error {
	add := func(name string, write func(io.Writer) error) error {
		part, err := zw.Create(name)
		if err != nil {
			return err
		}
		return write(part)
	}
	relations := func(name, list string) error {
		return add(name, func(w io.Writer) error {
			_, err := io.WriteString(w, xmlHeader+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`+list+`</Relationships>`)
			return err
		})
	}
	number := 0
	for i, s := range sheets {
		if len(s.charts) == 0 {
			continue
		}
		n := i + 1
		if err := relations(fmt.Sprintf("xl/worksheets/_rels/sheet%d.xml.rels", n), fmt.Sprintf(`<Relationship Id="rId1" Type="%s/drawing" Target="../drawings/drawing%d.xml"/>`, nsRelation, n)); err != nil {
			return err
		}
		if err := add(fmt.Sprintf("xl/drawings/drawing%d.xml", n), func(w io.Writer) error { return writeDrawing(w, s.charts) }); err != nil {
			return err
		}
		var list strings.Builder
		for c, chart := range s.charts {
			number++
			fmt.Fprintf(&list, `<Relationship Id="rId%d" Type="%s/chart" Target="../charts/chart%d.xml"/>`, c+1, nsRelation, number)
			if err := add(fmt.Sprintf("xl/charts/chart%d.xml", number), chart.write); err != nil {
				return err
			}
		}
		if err := relations(fmt.Sprintf("xl/drawings/_rels/drawing%d.xml.rels", n), list.String()); err != nil {
			return err
		}
	}
	return nil
}

const xmlHeader = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` + "\n"

func (s sheet) write(w io.Writer, selected bool) error {
	bw := bufio.NewWriterSize(w, 64<<10) // keeps the first error for Flush
	bw.WriteString(xmlHeader + `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="` + nsRelation + `"><sheetPr><tabColor rgb="` + s.tab + `"/><pageSetUpPr fitToPage="1"/></sheetPr>`)
	total := len(s.rows)
	if s.filter {
		total++ // header
	}
	fmt.Fprintf(bw, `<dimension ref="A1:%s%d"/>`, columnName(len(s.columns)-1), max(total, 1))
	bw.WriteString(`<sheetViews><sheetView showGridLines="0" workbookViewId="0"`)
	if selected {
		bw.WriteString(` tabSelected="1"`)
	}
	bw.WriteByte('>')
	if s.filter {
		if s.frozen > 0 {
			fmt.Fprintf(bw, `<pane xSplit="%d" ySplit="1" topLeftCell="%s2" activePane="bottomRight" state="frozen"/><selection pane="topRight"/><selection pane="bottomLeft"/><selection pane="bottomRight"/>`, s.frozen, columnName(s.frozen))
		} else {
			bw.WriteString(`<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft"/>`)
		}
	}
	bw.WriteString(`</sheetView></sheetViews><cols>`)
	for i, c := range s.columns {
		fmt.Fprintf(bw, `<col min="%d" max="%d" width="%g" customWidth="1"/>`, i+1, i+1, c.width)
	}
	bw.WriteString(`</cols><sheetData>`)

	refs := make([]string, len(s.columns))
	for i := range refs {
		refs[i] = columnName(i)
	}
	n := 0
	writeRow := func(r row) {
		n++
		number := strconv.Itoa(n)
		bw.WriteString(`<row r="` + number + `"`)
		if r.height > 0 {
			fmt.Fprintf(bw, ` ht="%g" customHeight="1"`, r.height)
		} else if lines := r.lines(); lines > 1 {
			fmt.Fprintf(bw, ` ht="%d" customHeight="1"`, lines*15)
		}
		bw.WriteByte('>')
		for i, c := range r.cells {
			writeCell(bw, refs[i], number, c)
		}
		bw.WriteString(`</row>`)
	}
	if s.filter {
		header := row{}
		for _, c := range s.columns {
			header.cells = append(header.cells, cell{c.title, styleHeader})
		}
		header.height = 22
		writeRow(header)
	}
	for _, r := range s.rows {
		writeRow(r)
	}
	bw.WriteString(`</sheetData>`)
	if s.filter {
		fmt.Fprintf(bw, `<autoFilter ref="A1:%s%d"/>`, refs[len(refs)-1], n)
	}
	if len(s.merges) > 0 {
		fmt.Fprintf(bw, `<mergeCells count="%d">`, len(s.merges))
		for _, ref := range s.merges {
			bw.WriteString(`<mergeCell ref="` + ref + `"/>`)
		}
		bw.WriteString(`</mergeCells>`)
	}
	if len(s.links) > 0 {
		bw.WriteString(`<hyperlinks>`)
		for _, l := range s.links {
			fmt.Fprintf(bw, `<hyperlink ref="%s" location="'%s'!A1" display="%s"/>`, l.cell, l.sheet, l.sheet)
		}
		bw.WriteString(`</hyperlinks>`)
	}
	page := `orientation="landscape" fitToHeight="0"`
	if len(s.charts) > 0 {
		page = `orientation="portrait"` // the dashboard prints on one page
	}
	bw.WriteString(`<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup ` + page + `/>`)
	if len(s.charts) > 0 {
		bw.WriteString(`<drawing r:id="rId1"/>`)
	}
	bw.WriteString(`</worksheet>`)
	return bw.Flush()
}

// lines returns how many text lines the row shows, up to 12 so that long
// script outputs stay browsable.
func (r row) lines() int {
	lines := 1
	for _, c := range r.cells {
		if s, ok := c.value.(string); ok {
			lines = max(lines, strings.Count(s, "\n")+1)
		}
	}
	return min(lines, 12)
}

// writeCell stores text as inline strings. Excel never evaluates those, so
// data sent by a scanned host cannot become a formula.
func writeCell(bw *bufio.Writer, col, row string, c cell) {
	if c.value == nil && c.style == styleNone {
		return
	}
	bw.WriteString(`<c r="` + col + row + `" s="` + strconv.Itoa(int(c.style)) + `"`)
	switch v := c.value.(type) {
	case int:
		bw.WriteString(`><v>` + strconv.Itoa(v) + `</v></c>`)
	case date:
		bw.WriteString(`><v>` + strconv.FormatFloat(float64(v), 'f', 8, 64) + `</v></c>`)
	case string:
		if v == "" {
			bw.WriteString(`/>`)
			return
		}
		bw.WriteString(` t="inlineStr"><is><t xml:space="preserve">`)
		writeText(bw, limitText(v))
		bw.WriteString(`</t></is></c>`)
	default:
		bw.WriteString(`/>`)
	}
}

// limitText cuts text that does not fit in a cell.
func limitText(s string) string {
	if len(s) <= maxCellUnits {
		return s
	}
	units, cut := 0, 0
	for i, r := range s {
		if units <= maxCellUnits-len(truncated) {
			cut = i
		}
		units++
		if r > 0xFFFF {
			units++
		}
	}
	if units <= maxCellUnits {
		return s
	}
	return s[:cut] + truncated
}

// writeText escapes XML and drops characters it cannot represent. Excel reads
// _xHHHH_ as a character code, so a literal one gets its underscore encoded.
func writeText(bw *bufio.Writer, s string) {
	last := 0
	for i, size := 0, 0; i < len(s); i += size {
		size = 1
		replacement := ""
		switch c := s[i]; {
		case c == '&':
			replacement = "&amp;"
		case c == '<':
			replacement = "&lt;"
		case c == '>':
			replacement = "&gt;"
		case c == '_' && isEscape(s[i:]):
			replacement = "_x005F_"
		case c == '\n' || c == '\t' || c >= 0x20 && c < utf8.RuneSelf:
			continue
		case c >= utf8.RuneSelf:
			var r rune
			r, size = utf8.DecodeRuneInString(s[i:])
			if r == utf8.RuneError && size == 1 {
				replacement = "\uFFFD"
			} else if r != 0xFFFE && r != 0xFFFF {
				continue
			}
		}
		bw.WriteString(s[last:i])
		bw.WriteString(replacement)
		last = i + size
	}
	bw.WriteString(s[last:])
}

func isEscape(s string) bool {
	if len(s) < 7 || s[1] != 'x' || s[6] != '_' {
		return false
	}
	_, err := strconv.ParseUint(s[2:6], 16, 16)
	return err == nil
}

// columnName converts 0 to "A", 25 to "Z" and 26 to "AA".
func columnName(i int) string {
	name := ""
	for i++; i > 0; i = (i - 1) / 26 {
		name = string(rune('A'+(i-1)%26)) + name
	}
	return name
}
