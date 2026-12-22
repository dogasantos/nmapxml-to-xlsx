package main

import (
	"fmt"
	"maps"
	"slices"
	"strings"
)

type style int

const (
	styleNone style = iota
	styleHeader
	styleBandA
	styleBandB
	styleDateA
	styleDateB
	styleExpired
	styleStrong
	styleTitle
	styleSubtitle
	styleLink
	styleFlag
	styleHit
	styleHitTLS
	styleCard // value and label styles for each card color
)

// styleCategory starts the plain and shaded styles of each category.
const styleCategory = styleCard + style(2*len(cardColors))

// Accent of each dashboard card, in order.
var cardColors = [6]string{"2563EB", "0891B2", "7C3AED", "059669", "0D9488", "DC2626"}

// categoryColors is shared by the Services sheet and the doughnut chart.
var categoryColors = map[string]string{
	"Web": "2563EB", "SSH": "0891B2", "Database": "D97706", "Remote access": "7C3AED", "File sharing": "059669",
	"Mail": "DB2777", "DNS": "4F46E5", "Directory": "CA8A04", "Other": "64748B", "Unidentified": "DC2626",
}

var categoryNames = slices.Sorted(maps.Keys(categoryColors))

func categoryStyle(name string, shaded bool) style {
	s := styleCategory + style(2*slices.Index(categoryNames, name))
	if shaded {
		s++
	}
	return s
}

// look describes a cell style. Colors are RRGGBB, empty means default.
type look struct {
	size          int
	bold          bool
	color, fill   string
	border        string // "line" under the cell, "sides" around it, or RRGGBB for a card with that accent
	align, valign string // horizontal and vertical alignment
	wrap, date    bool
	underline     bool
}

var looks = map[style]look{
	styleNone:     {},
	styleHeader:   {bold: true, color: "FFFFFF", fill: "0F2A4A", align: "left", valign: "center"},
	styleBandA:    {border: "line", align: "left", valign: "top", wrap: true},
	styleBandB:    {border: "line", align: "left", valign: "top", wrap: true, fill: "EAF2FB"},
	styleDateA:    {border: "line", align: "left", valign: "top", date: true},
	styleDateB:    {border: "line", align: "left", valign: "top", date: true, fill: "EAF2FB"},
	styleExpired:  {border: "line", align: "left", valign: "top", date: true, bold: true, color: "991B1B", fill: "FEE2E2"},
	styleStrong:   {border: "line", align: "left", valign: "top", bold: true, color: "0F2A4A"},
	styleTitle:    {size: 22, bold: true, color: "FFFFFF", fill: "0F2A4A", valign: "bottom", align: "left"},
	styleSubtitle: {color: "BFDBFE", fill: "0F2A4A", valign: "center", align: "left"},
	styleLink:     {bold: true, underline: true, color: "1D4ED8", fill: "DBEAFE", valign: "center", align: "center"},
	styleFlag:     {border: "line", align: "left", valign: "top", bold: true, color: "9A3412", fill: "FFEDD5"},
	styleHit:      {border: "line", align: "center", valign: "top", fill: "DBEAFE", color: "1E3A8A"},
	styleHitTLS:   {border: "line", align: "center", valign: "top", fill: "D1FAE5", color: "065F46"},
}

func init() {
	for i, color := range cardColors {
		looks[styleCard+style(2*i)] = look{size: 26, bold: true, color: color, fill: "F1F5F9", border: color, align: "center", valign: "center"}
		looks[styleCard+style(2*i+1)] = look{color: "475569", fill: "F1F5F9", border: "sides", align: "center", valign: "top"}
	}
	for i, name := range categoryNames {
		base := look{bold: true, color: categoryColors[name], border: "line", align: "left", valign: "top"}
		looks[styleCategory+style(2*i)] = base
		base.fill = looks[styleBandB].fill
		looks[styleCategory+style(2*i+1)] = base
	}
}

// pool numbers the distinct XML fragments of a style list.
type pool []string

func (p *pool) id(fragment string) int {
	for i, f := range *p {
		if f == fragment {
			return i
		}
	}
	*p = append(*p, fragment)
	return len(*p) - 1
}

func (p pool) xml(tag string) string {
	return fmt.Sprintf(`<%s count="%d">%s</%s>`, tag, len(p), strings.Join(p, ""), tag)
}

func stylesXML() string {
	solid := func(color string) string {
		return `<fill><patternFill patternType="solid"><fgColor rgb="FF` + color + `"/><bgColor indexed="64"/></patternFill></fill>`
	}
	var fonts, borders, formats pool
	fills := pool{`<fill><patternFill patternType="none"/></fill>`, `<fill><patternFill patternType="gray125"/></fill>`}
	for s := styleNone; int(s) < len(looks); s++ {
		l := looks[s]
		bold, size, color := "", 11, "1F2937"
		if l.bold {
			bold = "<b/>"
		}
		if l.underline {
			bold += "<u/>"
		}
		if l.size > 0 {
			size = l.size
		}
		if l.color != "" {
			color = l.color
		}
		font := fonts.id(fmt.Sprintf(`<font>%s<sz val="%d"/><color rgb="FF%s"/><name val="Calibri"/><family val="2"/></font>`, bold, size, color))
		fill := 0
		if l.fill != "" {
			fill = fills.id(solid(l.fill))
		}
		sides := `<left/><right/><top/><bottom/>`
		const gap = `style="thick"><color rgb="FFFFFFFF"/>` // white space between cards
		switch l.border {
		case "":
		case "line":
			sides = `<left/><right/><top/><bottom style="thin"><color rgb="FFD5DEE8"/></bottom>`
		case "sides":
			sides = `<left ` + gap + `</left><right ` + gap + `</right><top/><bottom/>`
		default:
			sides = `<left ` + gap + `</left><right ` + gap + `</right><top style="thick"><color rgb="FF` + l.border + `"/></top><bottom/>`
		}
		border := borders.id(`<border>` + sides + `<diagonal/></border>`)
		format := 0
		if l.date {
			format = 164
		}
		alignment := ""
		if l.align != "" {
			alignment += ` horizontal="` + l.align + `"`
			if l.align == "left" {
				alignment += ` indent="1"`
			}
		}
		if l.valign != "" {
			alignment += ` vertical="` + l.valign + `"`
		}
		if l.wrap {
			alignment += ` wrapText="1"`
		}
		if alignment != "" {
			alignment = `<alignment` + alignment + `/>`
		}
		// Appended directly: the position must match the style constant.
		formats = append(formats, fmt.Sprintf(`<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">%s</xf>`,
			format, font, fill, border, alignment))
	}
	return `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\-mm\-dd\ hh:mm"/></numFmts>` +
		fonts.xml("fonts") + fills.xml("fills") + borders.xml("borders") +
		`<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` + formats.xml("cellXfs") +
		`<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
}
