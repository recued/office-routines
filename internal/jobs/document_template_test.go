package jobs

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"errors"
	"io"
	"os"
	"path/filepath"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

func TestDocumentTemplateAndScopedRecipe(t *testing.T) {
	for _, app := range []ooxml.App{ooxml.WordApp, ooxml.SlidesApp} {
		t.Run(string(app), func(t *testing.T) {
			root := t.TempDir()
			template, part := writeTextTemplate(t, root, "master", app, false)
			templateBefore := readReportFixture(t, template)
			source := filepath.Join(root, "recipients.csv")
			writeReportFixture(t, source, []byte("file,person\nEast,Ada & Co\nWest,Lin\n"))
			draft := documentTemplate{Version: 1, Kind: documentTemplateKind, App: app,
				Template: filepath.Base(template), Source: documentSource{File: filepath.Base(source)},
				NameColumn: "file", Fields: []documentMapping{{Target: "Recipient", Source: "person"}}}
			job, err := json.Marshal(draft)
			if err != nil {
				t.Fatal(err)
			}
			jobPath := filepath.Join(root, "job.json")
			writeReportFixture(t, jobPath, job)
			out := filepath.Join(root, "fill")
			result, err := Run(t.Context(), Options{JobPath: jobPath, OutputPath: out}, nil, "")
			if err != nil || result.Rows != 2 || result.OfficeCLICalls != 0 {
				t.Fatalf("fill = %+v, %v", result, err)
			}
			east := filepath.Join(out, "East"+app.Extension())
			west := filepath.Join(out, "West"+app.Extension())
			assertTextPart(t, east, part, "Ada &amp; Co", "Preserve this")
			assertTextPart(t, west, part, "Lin", "Preserve this")

			library, err := recipes.Open(filepath.Join(root, "recipes"))
			if err != nil {
				t.Fatal(err)
			}
			if err := library.Save("recipient", recipes.Recipe{Version: 1, App: app,
				TextChanges: []recipes.TextChange{{Target: "Recipient", Parameter: "person"}}}); err != nil {
				t.Fatal(err)
			}
			options := recipes.Options{Name: "recipient", Files: []string{west, east}, Preview: true,
				Parameters: map[string]any{"person": " R&D "}, Output: filepath.Join(root, "replayed")}
			preview, err := library.Apply(t.Context(), options, nil)
			if err != nil || len(preview.Targets) != 2 || len(preview.Targets[0].Text) != 1 ||
				preview.Targets[0].Text[0].Before != "Lin" || preview.Targets[0].Text[0].After != " R&D " {
				t.Fatalf("recipe preview = %+v, %v", preview, err)
			}
			if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("recipe preview published results: %v", err)
			}
			options.Preview, options.ExpectedApp = false, ooxml.Excel
			if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), "belongs to") {
				t.Fatalf("different app accepted recipe: %v", err)
			}
			options.ExpectedApp = app
			duplicate, _ := writeTextTemplate(t, root, "duplicate", app, true)
			options.Files[1] = duplicate
			if _, err := library.Apply(t.Context(), options, nil); err == nil || !strings.Contains(err.Error(), "exactly once") {
				t.Fatalf("duplicate target accepted: %v", err)
			}
			if _, err := os.Stat(options.Output); !errors.Is(err, os.ErrNotExist) {
				t.Fatalf("failed replay published a partial batch: %v", err)
			}
			options.Files[1] = east
			replay, err := library.Apply(t.Context(), options, nil)
			if err != nil || len(replay.Targets) != 2 {
				t.Fatalf("recipe replay = %+v, %v", replay, err)
			}
			assertTextPart(t, replay.Targets[0].Output, part, " R&amp;D ", "Preserve this")
			assertTextPart(t, west, part, "Lin", "Preserve this")
			if !bytes.Equal(templateBefore, readReportFixture(t, template)) {
				t.Fatal("generation changed the original template")
			}
		})
	}
}

func writeTextTemplate(t *testing.T, root, name string, app ooxml.App, duplicate bool) (string, string) {
	t.Helper()
	const wordField = `<w:sdt><w:sdtPr><w:tag w:val="Recipient"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Initial</w:t></w:r></w:sdtContent></w:sdt>`
	const slideField = `<p:sp><p:nvSpPr><p:cNvPr name="Recipient"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>Initial</a:t></a:r></a:p></p:txBody></p:sp>`
	copies := 1
	if duplicate {
		copies++
	}
	parts := map[string]string{}
	part := "word/document.xml"
	if app == ooxml.WordApp {
		parts[part] = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p>` +
			strings.Repeat(wordField, copies) + `<w:r><w:t>Preserve this</w:t></w:r></w:p></w:body></w:document>`
	} else {
		part = "ppt/slides/slide1.xml"
		parts["ppt/presentation.xml"] = `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId r:id="rId1"/></p:sldIdLst></p:presentation>`
		parts["ppt/_rels/presentation.xml.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>`
		parts[part] = `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>` +
			strings.Repeat(slideField, copies) + `<p:sp><p:txBody><a:p><a:r><a:t>Preserve this</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`
	}
	file := filepath.Join(root, name+app.Extension())
	writeDocumentPackage(t, file, parts)
	return file, part
}

func writeDocumentPackage(t *testing.T, file string, parts map[string]string) {
	t.Helper()
	var archive bytes.Buffer
	writer := zip.NewWriter(&archive)
	for name, body := range parts {
		entry, err := writer.Create(name)
		if err != nil {
			t.Fatal(err)
		}
		if _, err := io.WriteString(entry, body); err != nil {
			t.Fatal(err)
		}
	}
	if err := writer.Close(); err != nil {
		t.Fatal(err)
	}
	writeReportFixture(t, file, archive.Bytes())
}

func assertTextPart(t *testing.T, file, part, value, neighbor string) {
	t.Helper()
	archive, err := zip.OpenReader(file)
	if err != nil {
		t.Fatal(err)
	}
	defer archive.Close()
	entry, err := archive.Open(part)
	if err != nil {
		t.Fatal(err)
	}
	defer entry.Close()
	body, err := io.ReadAll(entry)
	if err != nil || !strings.Contains(string(body), ">"+value+"</") || !strings.Contains(string(body), ">"+neighbor+"</") {
		t.Fatalf("unexpected text in %s: %s, %v", part, body, err)
	}
}

func TestRefreshChartUpdatesEmbeddedDataAndKeepsSeriesLinked(t *testing.T) {
	root := t.TempDir()
	const embedded = "ppt/embeddings/chart-data.xlsx"
	const chart = "ppt/charts/chart1.xml"
	const seriesRange = "'Chart Data'!$B$2:$B$3"
	workbook := excelize.NewFile()
	defer workbook.Close()
	if err := workbook.SetSheetName("Sheet1", "Chart Data"); err != nil {
		t.Fatal(err)
	}
	for i, row := range [][]any{{"Region", "Units", "Prior"}, {"North", 1, 10}, {"South", 2, 20}} {
		if err := workbook.SetSheetRow("Chart Data", "A"+string(rune('1'+i)), &row); err != nil {
			t.Fatal(err)
		}
	}
	data, err := workbook.WriteToBuffer()
	if err != nil {
		t.Fatal(err)
	}
	parts := map[string]string{
		"ppt/presentation.xml":             `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst><p:sldId r:id="rId1"/></p:sldIdLst></p:presentation>`,
		"ppt/_rels/presentation.xml.rels":  `<Relationships><Relationship Id="rId1" Target="slides/slide1.xml"/></Relationships>`,
		"ppt/slides/slide1.xml":            `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr name="Regional chart" id="4"/></p:nvGraphicFramePr><a:graphic><a:graphicData><c:chart r:id="rId2"/></a:graphicData></a:graphic></p:graphicFrame></p:sld>`,
		"ppt/slides/_rels/slide1.xml.rels": `<Relationships><Relationship Id="rId2" Target="../charts/chart1.xml"/></Relationships>`,
		"ppt/charts/_rels/chart1.xml.rels": `<Relationships><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/chart-data.xlsx"/></Relationships>`,
		chart: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea><c:barChart><c:ser><c:tx><c:v>Units</c:v></c:tx>
			<c:cat><c:strRef><c:f>'Chart Data'!$A$2:$A$3</c:f><c:strCache><c:pt idx="0"><c:v>North</c:v></c:pt><c:pt idx="1"><c:v>South</c:v></c:pt></c:strCache></c:strRef></c:cat>
			<c:val><c:numRef><c:f>` + seriesRange + `</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
			</c:ser></c:barChart></c:plotArea></c:chart><c:externalData r:id="rId3"/></c:chartSpace>`,
		embedded: string(data.Bytes()),
	}
	file := filepath.Join(root, "regional.pptx")
	writeDocumentPackage(t, file, parts)
	original := readReportFixture(t, file)
	writeReportFixture(t, filepath.Join(root, "source.csv"), []byte("region,units\nSouth,37\nNorth,42\n"))
	job := filepath.Join(root, "refresh.json")
	writeReportFixture(t, job, []byte(`{"version":1,"kind":"refresh_powerpoint_chart","deck":"regional.pptx","chart":"Regional chart","series":"Units","source":{"file":"source.csv"},"category_column":"region","value_column":"units"}`))
	output := filepath.Join(root, "refreshed")
	receipt, err := Run(t.Context(), Options{JobPath: job, OutputPath: output}, nil, "")
	if err != nil || receipt.Rows != 2 || receipt.OfficeCLICalls != 0 {
		t.Fatalf("refresh = %+v, %v", receipt, err)
	}
	result := filepath.Join(output, "regional.pptx")
	assertTextPart(t, result, chart, "42", seriesRange)
	archive, err := zip.OpenReader(result)
	if err != nil {
		t.Fatal(err)
	}
	defer archive.Close()
	reader, err := archive.Open(embedded)
	if err != nil {
		t.Fatal(err)
	}
	defer reader.Close()
	updated, err := excelize.OpenReader(reader)
	if err != nil {
		t.Fatal(err)
	}
	defer updated.Close()
	for cell, want := range map[string]string{"A2": "North", "B2": "42", "B3": "37", "C2": "10"} {
		if got, err := updated.GetCellValue("Chart Data", cell); err != nil || got != want {
			t.Fatalf("embedded %s = %q, %v; want %q", cell, got, err, want)
		}
	}
	if !bytes.Equal(original, readReportFixture(t, file)) {
		t.Fatal("refresh changed the original presentation")
	}
}
