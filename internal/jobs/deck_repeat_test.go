package jobs

import (
	"archive/zip"
	"bytes"
	"encoding/json"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"officeroutines/internal/ooxml"
)

func TestRepeatSlideJobBuildsOneDeckInSourceOrder(t *testing.T) {
	root := t.TempDir()
	deck := filepath.Join(root, "template.pptx")
	parts := repeatSlideFixture()
	writeDocumentPackage(t, deck, parts)
	original := readReportFixture(t, deck)
	data := filepath.Join(root, "records.csv")
	writeReportFixture(t, data, []byte("branch\nWest & Central\nNorth\n"))
	draft := repeatSlide{Version: 1, Kind: repeatSlideKind, SlideID: 257,
		Source: documentSource{File: data}, Fields: []documentMapping{{Target: "Branch", Source: "branch"}}}

	request := func(action, path string) any {
		t.Helper()
		payload, err := json.Marshal(struct {
			Action string      `json:"action"`
			Path   string      `json:"path,omitempty"`
			Draft  repeatSlide `json:"draft"`
		}{action, path, draft})
		if err != nil {
			t.Fatal(err)
		}
		reply, err := RunDocumentPane(t.Context(), ooxml.SlidesApp, deck, payload)
		if err != nil {
			t.Fatal(err)
		}
		return reply
	}
	preview := request("document-preview", "").(documentPreview)
	if preview.Rows != 2 || preview.Slides != 4 || len(preview.Sample) != 1 ||
		preview.Sample[0].Before != "Example branch" || preview.Sample[0].After != "West & Central" {
		t.Fatalf("unexpected slide preview: %+v", preview)
	}
	job := filepath.Join(root, "saved-job.json")
	request("document-save", job)
	output := filepath.Join(root, "review.pptx")
	receipt, err := Run(t.Context(), Options{JobPath: job, OutputPath: output}, nil, "")
	if err != nil || receipt.Rows != 2 || receipt.OfficeCLICalls != 0 {
		t.Fatalf("unexpected deck receipt: %+v, %v", receipt, err)
	}
	result, err := ooxml.ReadPowerPoint(output)
	if err != nil {
		t.Fatal(err)
	}
	var text []string
	for _, slide := range result.Slides {
		text = append(text, strings.Join(slide.Text, " "))
	}
	if !slices.Equal(text, []string{"Review cover", "West & Central", "North", "Closing slide"}) {
		t.Fatalf("saved deck order or mappings are wrong: %v", text)
	}
	saved := readRepeatSlideParts(t, output)
	for _, part := range []string{"ppt/slides/slide1.xml", "ppt/slides/slide3.xml", "ppt/slideLayouts/slideLayout1.xml"} {
		if saved[part] != parts[part] {
			t.Fatalf("unchanged package part %s differs in the output", part)
		}
	}
	var addedSlides []string
	for name := range saved {
		if path.Dir(name) == "ppt/slides" && parts[name] == "" {
			addedSlides = append(addedSlides, name)
		}
	}
	if len(addedSlides) != 1 {
		t.Fatalf("expected one additional slide part, got %v", addedSlides)
	}
	addedSlide := addedSlides[0]
	notes := repeatFixtureLink(t, saved, addedSlide, "notesSlide")
	originalNotes := "ppt/notesSlides/notesSlide1.xml"
	if notes == originalNotes || saved[notes] != parts[originalNotes] ||
		repeatFixtureLink(t, saved, notes, "slide") != addedSlide {
		t.Fatal("the repeated slide did not retain independent speaker notes")
	}
	var presentation struct {
		SectionMembers []struct {
			ID uint32 `xml:"id,attr"`
		} `xml:"extLst>ext>sectionLst>section>sldIdLst>sldId"`
	}
	if err := xml.Unmarshal([]byte(saved["ppt/presentation.xml"]), &presentation); err != nil {
		t.Fatal(err)
	}
	var members []uint32
	for _, entry := range presentation.SectionMembers {
		members = append(members, entry.ID)
	}
	if len(members) != 4 || members[0] != 256 || members[1] != 257 || members[2] <= 258 || members[3] != 258 {
		t.Fatalf("the repeated slide was not added in order within its section: %v", members)
	}
	if !bytes.Equal(original, readReportFixture(t, deck)) {
		t.Fatal("deck generation changed the source")
	}

	writeReportFixture(t, data, []byte("branch\nWest\n\"unsupported\nmultiline\"\n"))
	failed := filepath.Join(root, "failed.pptx")
	if _, err := Run(t.Context(), Options{JobPath: job, OutputPath: failed}, nil, ""); err == nil || !strings.Contains(err.Error(), "single-line") {
		t.Fatalf("a late invalid row was accepted: %v", err)
	}
	if _, err := os.Stat(failed); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("a partial deck was published: %v", err)
	}
}

func repeatFixtureLink(t *testing.T, parts map[string]string, owner, kind string) string {
	t.Helper()
	var relationships struct {
		Items []struct {
			Kind   string `xml:"Type,attr"`
			Target string `xml:"Target,attr"`
		} `xml:"Relationship"`
	}
	relPart := path.Join(path.Dir(owner), "_rels", path.Base(owner)+".rels")
	if err := xml.Unmarshal([]byte(parts[relPart]), &relationships); err != nil {
		t.Fatal(err)
	}
	for _, item := range relationships.Items {
		if path.Base(item.Kind) == kind {
			if target, absolute := strings.CutPrefix(item.Target, "/"); absolute {
				return target
			}
			return path.Join(path.Dir(owner), item.Target)
		}
	}
	t.Fatalf("no %s relationship in %s", kind, relPart)
	return ""
}

func repeatSlideFixture() map[string]string {
	const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	const relations = "http://schemas.openxmlformats.org/package/2006/relationships"
	parts := map[string]string{
		"[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`,
		"ppt/presentation.xml": `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="` + office + `" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
			<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/><p:sldId id="258" r:id="rId3"/></p:sldIdLst>
			<p:extLst><p:ext><p14:sectionLst><p14:section><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/><p14:sldId id="258"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst>
			</p:presentation>`,
		"ppt/slideLayouts/slideLayout1.xml": "<layout />",
		"ppt/notesMasters/notesMaster1.xml": "<notesMaster />",
		"ppt/notesSlides/notesSlide1.xml":   "<notes>Use the fiscal calendar.</notes>",
		"ppt/notesSlides/_rels/notesSlide1.xml.rels": `<Relationships xmlns="` + relations + `">
			<Relationship Id="rId1" Type="` + office + `/notesMaster" Target="../notesMasters/notesMaster1.xml"/>
			<Relationship Id="rId2" Type="` + office + `/slide" Target="../slides/slide2.xml"/>
		</Relationships>`,
	}
	var presentationLinks strings.Builder
	fmt.Fprintf(&presentationLinks, `<Relationships xmlns="%s">`, relations)
	for index, text := range []string{"Review cover", "Example branch", "Closing slide"} {
		number := index + 1
		fmt.Fprintf(&presentationLinks, `<Relationship Id="rId%d" Type="%s/slide" Target="slides/slide%d.xml"/>`, number, office, number)
		parts[fmt.Sprintf("ppt/slides/slide%d.xml", number)] =
			`<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
			<p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr name="Branch"/></p:nvSpPr><p:txBody><a:p><a:r><a:t>` +
				text + `</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>`
		links := `<Relationships xmlns="` + relations + `">
			<Relationship Id="rId1" Type="` + office + `/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`
		if number == 2 {
			links += `<Relationship Id="rId2" Type="` + office + `/notesSlide" Target="../notesSlides/notesSlide1.xml"/>`
		}
		parts[fmt.Sprintf("ppt/slides/_rels/slide%d.xml.rels", number)] = links + "</Relationships>"
	}
	parts["ppt/_rels/presentation.xml.rels"] = presentationLinks.String() + "</Relationships>"
	return parts
}

func readRepeatSlideParts(t *testing.T, path string) map[string]string {
	t.Helper()
	archive, err := zip.OpenReader(path)
	if err != nil {
		t.Fatal(err)
	}
	defer archive.Close()
	parts := make(map[string]string)
	for _, entry := range archive.File {
		part, err := entry.Open()
		if err != nil {
			t.Fatal(err)
		}
		body, err := io.ReadAll(part)
		part.Close()
		if err != nil {
			t.Fatal(err)
		}
		parts[entry.Name] = string(body)
	}
	return parts
}
