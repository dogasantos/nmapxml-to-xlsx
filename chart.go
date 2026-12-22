package main

import (
	"bufio"
	"fmt"
	"io"
	"strings"
)

type chartKind int

const (
	chartBar chartKind = iota
	chartDoughnut
)

// chart is anchored to dashboard cells and reads its data from two adjacent
// columns of another sheet, starting at row 2.
type chart struct {
	title, color                   string
	kind                           chartKind
	data                           []count
	sheet                          string
	column                         int
	fromCol, toCol, fromRow, toRow int
}

// palette colors the bar charts, in order.
var palette = []string{"2563EB", "0891B2", "7C3AED", "D97706", "059669", "4F46E5"}

const (
	nsChart    = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	nsMain     = "http://schemas.openxmlformats.org/drawingml/2006/main"
	nsRelation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)

func writeDrawing(w io.Writer, charts []chart) error {
	bw := bufio.NewWriter(w)
	fmt.Fprintf(bw, `%s<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="%s">`, xmlHeader, nsMain)
	const end = 860000 // EMU into the last column, which leaves a gap between charts
	for i, c := range charts {
		fmt.Fprintf(bw, `<xdr:twoCellAnchor><xdr:from><xdr:col>%d</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`, c.fromCol, c.fromRow)
		fmt.Fprintf(bw, `<xdr:to><xdr:col>%d</xdr:col><xdr:colOff>%d</xdr:colOff><xdr:row>%d</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>`, c.toCol-1, end, c.toRow)
		fmt.Fprintf(bw, `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="%d" name="%s"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>`, i+2, c.title)
		fmt.Fprintf(bw, `<a:graphic><a:graphicData uri="%s"><c:chart xmlns:c="%s" xmlns:r="%s" r:id="rId%d"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`, nsChart, nsChart, nsRelation, i+1)
	}
	bw.WriteString(`</xdr:wsDr>`)
	return bw.Flush()
}

func (c chart) write(w io.Writer) error {
	bw := bufio.NewWriter(w)
	fmt.Fprintf(bw, `%s<c:chartSpace xmlns:c="%s" xmlns:a="%s" xmlns:r="%s"><c:roundedCorners val="0"/><c:chart>`, xmlHeader, nsChart, nsMain, nsRelation)
	fmt.Fprintf(bw, `<c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1300" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1300" b="1"><a:solidFill><a:srgbClr val="0F2A4A"/></a:solidFill></a:rPr><a:t>%s</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>`, c.title)
	if c.kind == chartDoughnut {
		bw.WriteString(`<c:doughnutChart><c:varyColors val="1"/>`)
		c.series(bw)
		bw.WriteString(`<c:firstSliceAng val="0"/><c:holeSize val="58"/></c:doughnutChart></c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>`)
	} else {
		bw.WriteString(`<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>`)
		c.series(bw)
		bw.WriteString(`<c:gapWidth val="45"/><c:axId val="1001"/><c:axId val="1002"/></c:barChart>`)
		bw.WriteString(`<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="1002"/><c:crosses val="autoZero"/><c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="1"/></c:catAx>`)
		bw.WriteString(`<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="1"/><c:axPos val="t"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1001"/><c:crosses val="autoZero"/></c:valAx></c:plotArea>`)
	}
	bw.WriteString(`<c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D5DEE8"/></a:solidFill></a:ln></c:spPr><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="334155"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:chartSpace>`)
	return bw.Flush()
}

// series writes the data references along with their cached values, which
// viewers that do not recalculate need.
func (c chart) series(bw *bufio.Writer) {
	bw.WriteString(`<c:ser><c:idx val="0"/><c:order val="0"/>`)
	if c.kind == chartDoughnut {
		for i, d := range c.data {
			fmt.Fprintf(bw, `<c:dPt><c:idx val="%d"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`, i, categoryColors[d.name])
		}
		bw.WriteString(`<c:dLbls><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`)
	} else {
		fmt.Fprintf(bw, `<c:spPr><a:solidFill><a:srgbClr val="%s"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>`, c.color)
		bw.WriteString(`<c:dLbls><c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`)
	}
	ref := func(column int) string {
		name := columnName(column)
		return fmt.Sprintf("%s!$%s$2:$%s$%d", c.sheet, name, name, len(c.data)+1)
	}
	fmt.Fprintf(bw, `<c:cat><c:strRef><c:f>%s</c:f><c:strCache><c:ptCount val="%d"/>`, ref(c.column), len(c.data))
	for i, d := range c.data {
		fmt.Fprintf(bw, `<c:pt idx="%d"><c:v>`, i)
		writeText(bw, strings.ReplaceAll(d.name, "\n", " "))
		bw.WriteString(`</c:v></c:pt>`)
	}
	fmt.Fprintf(bw, `</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>%s</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="%d"/>`, ref(c.column+1), len(c.data))
	for i, d := range c.data {
		fmt.Fprintf(bw, `<c:pt idx="%d"><c:v>%d</c:v></c:pt>`, i, d.n)
	}
	bw.WriteString(`</c:numCache></c:numRef></c:val></c:ser>`)
}
