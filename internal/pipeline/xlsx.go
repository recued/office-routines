package pipeline

import (
	"archive/zip"
	"bufio"
	"bytes"
	"encoding/xml"
	"fmt"
	"io"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
	"officerelay/internal/ooxml"
)

const (
	sheetNS   = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
	packageNS = "http://schemas.openxmlformats.org/package/2006/relationships"
	officeNS  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)

// xlsxStream writes the worksheet directly into the output archive. Metadata
// that depends on the final row count follows it as separate ZIP entries.
type xlsxStream struct {
	book    *zip.Writer
	sheet   *bufio.Writer
	columns []Column
	letters []string
	styles  map[int]int
	scales  []int
}

func openXLSX(output io.Writer, columns []Column) (*xlsxStream, error) {
	stream := &xlsxStream{book: zip.NewWriter(output), columns: columns, styles: make(map[int]int)}
	for i, column := range columns {
		letter, err := excelize.ColumnNumberToName(i + 1)
		if err != nil {
			return nil, err
		}
		stream.letters = append(stream.letters, letter)
		if column.Type == "decimal" && stream.styles[column.Scale] == 0 {
			stream.scales = append(stream.scales, column.Scale)
			stream.styles[column.Scale] = len(stream.scales)
		}
	}
	sheet, err := stream.book.Create("xl/worksheets/sheet1.xml")
	if err != nil {
		return nil, err
	}
	stream.sheet = bufio.NewWriterSize(sheet, 32<<10)
	_, err = fmt.Fprintf(stream.sheet, `<worksheet xmlns="%s" xmlns:r="%s"><sheetData>`, sheetNS, officeNS)
	return stream, err
}

func (stream *xlsxStream) row(number int, text []string, values []any) error {
	if number > excelize.TotalRows {
		return fmt.Errorf("worksheet exceeds Excel's row limit")
	}
	line := strconv.Itoa(number)
	if _, err := fmt.Fprintf(stream.sheet, `<row r="%s">`, line); err != nil {
		return err
	}
	for i, field := range text {
		if values != nil && values[i] == nil {
			continue
		}
		address := stream.letters[i] + line
		column := stream.columns[i]
		if values != nil {
			switch column.Type {
			case "integer", "decimal":
				number := values[i].(int64)
				if number >= -999_999_999_999_999 && number <= 999_999_999_999_999 {
					style := 0
					if column.Type == "decimal" {
						style = stream.styles[column.Scale]
						if column.Scale > 0 {
							field = strings.TrimRight(strings.TrimRight(field, "0"), ".")
						}
					}
					if _, err := fmt.Fprintf(stream.sheet, `<c r="%s" s="%d"><v>%s</v></c>`, address, style, field); err != nil {
						return err
					}
					continue
				}
			case "boolean":
				if _, err := fmt.Fprintf(stream.sheet, `<c r="%s" t="b"><v>%d</v></c>`, address, values[i].(int64)); err != nil {
					return err
				}
				continue
			}
		}
		if err := stream.textCell(address, field); err != nil {
			return err
		}
	}
	_, err := stream.sheet.WriteString(`</row>`)
	return err
}

func (stream *xlsxStream) textCell(address, field string) error {
	units := 0
	for _, character := range field {
		units++
		if character >= 0x10000 {
			units++
		}
		if units > 32767 {
			return fmt.Errorf("cell %s exceeds Excel's text length limit", address)
		}
	}
	if _, err := fmt.Fprintf(stream.sheet, `<c r="%s" t="inlineStr"><is><t xml:space="preserve">`, address); err != nil {
		return err
	}
	if err := xml.EscapeText(stream.sheet, []byte(ooxml.EncodeExcelText(field))); err != nil {
		return err
	}
	_, err := stream.sheet.WriteString(`</t></is></c>`)
	return err
}

func (stream *xlsxStream) finish(rows int) error {
	const tableLink = `<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`
	tail := "</sheetData>"
	if rows > 1 {
		tail += tableLink
	}
	if _, err := stream.sheet.WriteString(tail + "</worksheet>"); err != nil {
		return err
	}
	if err := stream.sheet.Flush(); err != nil {
		return err
	}
	const contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml."
	tableType := ""
	if rows > 1 {
		tableType = `<Override PartName="/xl/tables/table1.xml" ContentType="` + contentType + `table+xml"/>`
	}
	parts := []struct{ name, xml string }{
		{"[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
			`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
			`<Default Extension="xml" ContentType="application/xml"/>` +
			`<Override PartName="/xl/workbook.xml" ContentType="` + contentType + `sheet.main+xml"/>` +
			`<Override PartName="/xl/worksheets/sheet1.xml" ContentType="` + contentType + `worksheet+xml"/>` +
			`<Override PartName="/xl/styles.xml" ContentType="` + contentType + `styles+xml"/>` + tableType + `</Types>`},
		{"_rels/.rels", `<Relationships xmlns="` + packageNS + `"><Relationship Id="rId1" Type="` + officeNS + `/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
		{"xl/workbook.xml", `<workbook xmlns="` + sheetNS + `" xmlns:r="` + officeNS + `"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`},
		{"xl/_rels/workbook.xml.rels", `<Relationships xmlns="` + packageNS + `"><Relationship Id="rId1" Type="` + officeNS + `/worksheet" Target="worksheets/sheet1.xml"/>` +
			`<Relationship Id="rId2" Type="` + officeNS + `/styles" Target="styles.xml"/></Relationships>`},
		{"xl/styles.xml", stream.styleSheet()},
	}
	for _, part := range parts {
		if err := stream.part(part.name, part.xml); err != nil {
			return err
		}
	}
	if rows > 1 {
		link := `<Relationships xmlns="` + packageNS + `"><Relationship Id="rId1" Type="` + officeNS + `/table" Target="../tables/table1.xml"/></Relationships>`
		if err := stream.part("xl/worksheets/_rels/sheet1.xml.rels", link); err != nil {
			return err
		}
		if err := stream.writeTable(rows); err != nil {
			return err
		}
	}
	return stream.book.Close()
}

func (stream *xlsxStream) part(name, value string) error {
	part, err := stream.book.Create(name)
	if err != nil {
		return err
	}
	_, err = io.WriteString(part, value)
	return err
}

func (stream *xlsxStream) writeTable(rows int) error {
	part, err := stream.book.Create("xl/tables/table1.xml")
	if err != nil {
		return err
	}
	region := "A1:" + stream.letters[len(stream.letters)-1] + strconv.Itoa(rows)
	_, err = fmt.Fprintf(part, `<table xmlns="%s" id="1" name="Result" displayName="Result" ref="%s" totalsRowShown="0"><autoFilter ref="%s"/><tableColumns count="%d">`, sheetNS, region, region, len(stream.columns))
	if err != nil {
		return err
	}
	for i, column := range stream.columns {
		if _, err := fmt.Fprintf(part, `<tableColumn id="%d" name="`, i+1); err != nil {
			return err
		}
		if err := xml.EscapeText(part, []byte(ooxml.EncodeExcelText(column.Name))); err != nil {
			return err
		}
		if _, err := io.WriteString(part, `"/>`); err != nil {
			return err
		}
	}
	_, err = io.WriteString(part, `</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>`)
	return err
}

func (stream *xlsxStream) styleSheet() string {
	var sheet bytes.Buffer
	fmt.Fprintf(&sheet, `<styleSheet xmlns="%s">`, sheetNS)
	if len(stream.scales) > 0 {
		fmt.Fprintf(&sheet, `<numFmts count="%d">`, len(stream.scales))
		for _, scale := range stream.scales {
			code := "0"
			if scale > 0 {
				code += "." + strings.Repeat("0", scale)
			}
			fmt.Fprintf(&sheet, `<numFmt numFmtId="%d" formatCode="%s"/>`, 163+stream.styles[scale], code)
		}
		sheet.WriteString(`</numFmts>`)
	}
	sheet.WriteString(`<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
		`<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
		`<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
		`<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`)
	fmt.Fprintf(&sheet, `<cellXfs count="%d"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`, len(stream.scales)+1)
	for _, scale := range stream.scales {
		fmt.Fprintf(&sheet, `<xf numFmtId="%d" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`, 163+stream.styles[scale])
	}
	sheet.WriteString(`</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`)
	return sheet.String()
}
