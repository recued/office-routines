package ooxml

import (
	"archive/zip"
	"bytes"
	"crypto/sha256"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"
)

func TestWordReadbackRejectsChangedHeaderStyle(t *testing.T) {
	root := t.TempDir()
	document := `<w:document xmlns:w="` + wordNS + `"><w:body><w:p><w:r><w:t>Invoice {{invoice}}</w:t></w:r></w:p></w:body></w:document>`
	header := `<w:hdr xmlns:w="` + wordNS + `"><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr><w:r><w:t>North &amp; Co</w:t></w:r></w:p></w:hdr>`
	read := func(name, body, heading string) Word {
		t.Helper()
		path := filepath.Join(root, name+".docx")
		payload := zipReadbackFixture(t, map[string]string{"word/document.xml": body, "word/header1.xml": heading})
		if err := os.WriteFile(path, payload, 0o600); err != nil {
			t.Fatal(err)
		}
		result, err := ReadWord(path)
		if err != nil {
			t.Fatal(err)
		}
		return result
	}
	expected := read("template", document, header)
	merged := strings.ReplaceAll(document, "{{invoice}}", "0042")
	replacements := strings.NewReplacer("{{invoice}}", "0042")
	if err := CheckWord(expected, read("merged", merged, header), replacements, 0, nil); err != nil {
		t.Fatal(err)
	}
	changed := read("changed", merged, strings.ReplaceAll(header, `w:val="Header"`, `w:val="Normal"`))
	if err := CheckWord(expected, changed, replacements, 0, nil); err == nil || !strings.Contains(err.Error(), "word/header1.xml") {
		t.Fatalf("changed header style verified: %v", err)
	}
}

func TestExcelReadbackChecksEmbeddedPictureBytes(t *testing.T) {
	const media = "synthetic picture data"
	payload := zipReadbackFixture(t, map[string]string{
		"xl/workbook.xml": `<workbook/>`,
		"xl/_rels/workbook.xml.rels": `<Relationships>
<Relationship Id="m" Type="types/sheetMetadata" Target="metadata.xml"/>
<Relationship Id="d" Type="types/rdRichValue" Target="richData/value.xml"/>
<Relationship Id="s" Type="types/rdRichValueStructure" Target="richData/structure.xml"/>
<Relationship Id="r" Type="types/richValueRel" Target="richData/refs.xml"/>
</Relationships>`,
		"xl/metadata.xml": `<metadata>
<metadataTypes><metadataType name="XLRICHVALUE"/></metadataTypes>
<futureMetadata name="XLRICHVALUE"><bk><extLst><ext><rvb i="0"/></ext></extLst></bk></futureMetadata>
<valueMetadata><bk><rc t="1" v="0"/></bk></valueMetadata>
</metadata>`,
		"xl/richData/value.xml":           `<data><rv s="0"><v>0</v></rv></data>`,
		"xl/richData/structure.xml":       `<types><s t="_localImage"><k n="_rvRel:LocalImageIdentifier"/></s></types>`,
		"xl/richData/refs.xml":            `<refs xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><rel r:id="pic"/></refs>`,
		"xl/richData/_rels/refs.xml.rels": `<Relationships><Relationship Id="pic" Type="types/image" Target="../media/image.png"/></Relationships>`,
		"xl/media/image.png":              media,
	})
	book, err := OpenWorkbook(bytes.NewReader(payload), int64(len(payload)))
	if err != nil {
		t.Fatal(err)
	}
	cell := ExcelCell{Type: "e", ValueMetadata: 1}
	if err := book.CheckCellImage(cell, int64(len(media)), sha256.Sum256([]byte(media))); err != nil {
		t.Fatal(err)
	}
	other := sha256.Sum256([]byte("different picture data"))
	if err := book.CheckCellImage(cell, int64(len(media)), other); err == nil || !strings.Contains(err.Error(), "image bytes differ") {
		t.Fatalf("different picture verified: %v", err)
	}
}

func zipReadbackFixture(t *testing.T, parts map[string]string) []byte {
	t.Helper()
	var buffer bytes.Buffer
	writer := zip.NewWriter(&buffer)
	for name, contents := range parts {
		part, err := writer.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.WriteString(part, contents); err != nil {
			t.Fatal(err)
		}
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	return buffer.Bytes()
}
