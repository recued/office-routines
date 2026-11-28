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

var testPane = TaskPane{ID: "be59a759-cc73-4a3f-b603-2bf041c471c5", Version: "0.1.0.0"}

const deckTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
	`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
	`<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
	`<Default Extension="xml" ContentType="application/xml"/>` +
	`<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/></Types>`

const deckLinks = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
	`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
	`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`

func deckParts() map[string]string {
	return map[string]string{
		"[Content_Types].xml":    deckTypes,
		"_rels/.rels":            deckLinks,
		"ppt/presentation.xml":   `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,
		"ppt/slides/slide1.xml":  `<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,
		"docProps/app.xml":       `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"/>`,
		"ppt/media/image1.png":   "\x89PNG not really",
		"ppt/theme/theme1.xml":   `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office"/>`,
		"ppt/slides/_rels/x.rel": "not xml at all, and never read",
	}
}

func writePackage(t *testing.T, parts map[string]string) string {
	t.Helper()
	file := filepath.Join(t.TempDir(), "Deck.pptx")
	if err := os.WriteFile(file, zipReadbackFixture(t, parts), 0o600); err != nil {
		t.Fatal(err)
	}
	return file
}

func readPackage(t *testing.T, file string) map[string]string {
	t.Helper()
	archive, err := zip.OpenReader(file)
	if err != nil {
		t.Fatal(err)
	}
	defer archive.Close()
	parts := map[string]string{}
	for _, entry := range archive.File {
		reader, err := entry.Open()
		if err != nil {
			t.Fatal(err)
		}
		content, err := io.ReadAll(reader)
		reader.Close()
		if err != nil {
			t.Fatal(err)
		}
		parts[entry.Name] = string(content)
	}
	return parts
}

func digestOf(t *testing.T, file string) [32]byte {
	t.Helper()
	content, err := os.ReadFile(file)
	if err != nil {
		t.Fatal(err)
	}
	return sha256.Sum256(content)
}

func TestAddTaskPaneMakesOfficeOpenThePaneAndLeavesEveryOtherPartAsItWas(t *testing.T) {
	original := deckParts()
	file := writePackage(t, original)
	if opens, err := OpensTaskPane(file, testPane); err != nil || opens {
		t.Fatalf("before: opens %v, %v", opens, err)
	}
	added, err := AddTaskPane(t.Context(), file, testPane)
	if err != nil || !added {
		t.Fatalf("AddTaskPane = %v, %v", added, err)
	}
	parts := readPackage(t, file)
	for name, content := range original {
		if name == "[Content_Types].xml" || name == "_rels/.rels" {
			continue
		}
		if parts[name] != content {
			t.Errorf("%s changed", name)
		}
	}
	panes := parts["ppt/webextensions/taskpanes.xml"]
	extension := parts["ppt/webextensions/webextension1.xml"]
	for _, want := range []string{`visibility="1"`, `r:id="rId1"`} {
		if !strings.Contains(panes, want) {
			t.Errorf("task panes %q lack %s", panes, want)
		}
	}
	if !strings.Contains(parts["ppt/webextensions/_rels/taskpanes.xml.rels"], `Target="webextension1.xml"`) {
		t.Errorf("task pane links = %s", parts["ppt/webextensions/_rels/taskpanes.xml.rels"])
	}
	for _, want := range []string{`id="` + testPane.ID + `"`, `version="0.1.0.0"`, `store="developer"`, `storeType="Registry"`} {
		if !strings.Contains(extension, want) {
			t.Errorf("web extension %q lacks %s", extension, want)
		}
	}
	if !strings.Contains(parts["_rels/.rels"], `Target="ppt/webextensions/taskpanes.xml"`) || !strings.Contains(parts["_rels/.rels"], `Id="rId2"`) {
		t.Errorf("package links = %s", parts["_rels/.rels"])
	}
	for _, want := range []string{`PartName="/ppt/webextensions/taskpanes.xml"`, `PartName="/ppt/webextensions/webextension1.xml"`} {
		if !strings.Contains(parts["[Content_Types].xml"], want) {
			t.Errorf("content types lack %s", want)
		}
	}
	if opens, err := OpensTaskPane(file, testPane); err != nil || !opens {
		t.Fatalf("after: opens %v, %v", opens, err)
	}
	before := digestOf(t, file)
	if again, err := AddTaskPane(t.Context(), file, testPane); err != nil || again {
		t.Fatalf("a second AddTaskPane = %v, %v", again, err)
	}
	if digestOf(t, file) != before {
		t.Fatal("a package that already opens the pane was rewritten")
	}
}

func withPanes(panes string, extensions map[string]string) map[string]string {
	parts := deckParts()
	parts["_rels/.rels"] = strings.Replace(deckLinks, "</Relationships>",
		`<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="ppt/webextensions/taskpanes.xml"/></Relationships>`, 1)
	parts["ppt/webextensions/taskpanes.xml"] = `<?xml version="1.0" encoding="UTF-8"?><wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">` +
		panes + `</wetp:taskpanes>`
	links := ""
	number := 0
	for name := range extensions {
		number++
		links += `<Relationship Id="rId` + string(rune('0'+number)) + `" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="` + name + `"/>`
	}
	parts["ppt/webextensions/_rels/taskpanes.xml.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` + links + `</Relationships>`
	for name, id := range extensions {
		parts["ppt/webextensions/"+name] = `<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{1}">` +
			`<we:reference id="` + id + `" version="1.0.0.0" store="developer" storeType="Registry"/></we:webextension>`
	}
	return parts
}

func pane(link, visibility string) string {
	return `<wetp:taskpane dockstate="right" visibility="` + visibility + `" width="350" row="1">` +
		`<wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="` + link + `"/></wetp:taskpane>`
}

func TestAddTaskPaneShowsAHiddenPaneAndAddsOneBesideAnotherAddIn(t *testing.T) {
	other := "11111111-2222-3333-4444-555555555555"
	hidden := withPanes(pane("rId1", "1")+pane("rId2", "0"), map[string]string{"webextension1.xml": other})
	hidden["ppt/webextensions/_rels/taskpanes.xml.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
		`<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/>` +
		`<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="/ppt/webextensions/webextension2.xml"/></Relationships>`
	hidden["ppt/webextensions/webextension2.xml"] = `<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{2}">` +
		`<we:reference id="{` + strings.ToUpper(testPane.ID) + `}" version="0.1.0.0" store="developer" storeType="Registry"/></we:webextension>`
	file := writePackage(t, hidden)
	if added, err := AddTaskPane(t.Context(), file, testPane); err != nil || !added {
		t.Fatalf("show the hidden pane = %v, %v", added, err)
	}
	parts := readPackage(t, file)
	if len(parts) != len(hidden) {
		t.Fatalf("showing a hidden pane added parts: %d, not %d", len(parts), len(hidden))
	}
	if strings.Count(parts["ppt/webextensions/taskpanes.xml"], `visibility="1"`) != 2 {
		t.Fatalf("task panes = %s", parts["ppt/webextensions/taskpanes.xml"])
	}
	for name, content := range hidden {
		if name != "ppt/webextensions/taskpanes.xml" && parts[name] != content {
			t.Errorf("%s changed", name)
		}
	}

	beside := withPanes(pane("rId1", "1"), map[string]string{"webextension1.xml": other})
	file = writePackage(t, beside)
	if added, err := AddTaskPane(t.Context(), file, testPane); err != nil || !added {
		t.Fatalf("add beside another add-in = %v, %v", added, err)
	}
	parts = readPackage(t, file)
	if !strings.Contains(parts["ppt/webextensions/webextension2.xml"], testPane.ID) ||
		!strings.Contains(parts["ppt/webextensions/taskpanes.xml"], `row="2"`) ||
		!strings.Contains(parts["ppt/webextensions/_rels/taskpanes.xml.rels"], `Id="rId2"`) ||
		!strings.Contains(parts["[Content_Types].xml"], `PartName="/ppt/webextensions/webextension2.xml"`) {
		t.Fatalf("parts after adding beside another add-in: %v", parts)
	}
	if parts["ppt/webextensions/webextension1.xml"] != beside["ppt/webextensions/webextension1.xml"] {
		t.Fatal("the other add-in's part changed")
	}
	if opens, err := OpensTaskPane(file, testPane); err != nil || !opens {
		t.Fatalf("opens = %v, %v", opens, err)
	}
}

func TestAddTaskPaneRefusesWhatItCannotNameOrPlace(t *testing.T) {
	file := writePackage(t, deckParts())
	before := digestOf(t, file)
	for name, bad := range map[string]TaskPane{
		"no id":         {Version: "0.1.0.0"},
		"braced id":     {ID: "{" + testPane.ID + "}", Version: "0.1.0.0"},
		"markup in id":  {ID: `be59a759-cc73-4a3f-b603-2bf041c4"/><x`, Version: "0.1.0.0"},
		"wrong version": {ID: testPane.ID, Version: "1.0 beta"},
	} {
		if _, err := AddTaskPane(t.Context(), file, bad); err == nil {
			t.Errorf("%s: accepted", name)
		}
	}
	unlisted := deckParts()
	unlisted["_rels/.rels"] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`
	other := writePackage(t, unlisted)
	if _, err := AddTaskPane(t.Context(), other, testPane); err == nil || !strings.Contains(err.Error(), "main document") {
		t.Errorf("a package with no main document = %v", err)
	}
	if digestOf(t, file) != before {
		t.Fatal("a refused pane changed the file")
	}
}

func TestAddTaskPaneWritesInTheRootsOwnPrefix(t *testing.T) {
	prefixed := deckParts()
	prefixed["[Content_Types].xml"] = strings.NewReplacer("<Types xmlns=", "<ns0:Types xmlns:ns0=", "</Types>", "</ns0:Types>",
		"<Default ", "<ns0:Default ", "<Override ", "<ns0:Override ").Replace(deckTypes)
	file := writePackage(t, prefixed)
	if added, err := AddTaskPane(t.Context(), file, testPane); err != nil || !added {
		t.Fatalf("AddTaskPane = %v, %v", added, err)
	}
	types := readPackage(t, file)["[Content_Types].xml"]
	if !strings.Contains(types, `<ns0:Override PartName="/ppt/webextensions/taskpanes.xml"`) {
		t.Fatalf("content types = %s", types)
	}
	expanded, err := appendChild([]byte(`<Types xmlns="x"/>`), func(prefix string) string { return `<Override/>` })
	if err != nil || !bytes.Equal(expanded, []byte(`<Types xmlns="x"><Override/></Types>`)) {
		t.Fatalf("an empty root = %s, %v", expanded, err)
	}
}

// The readback refuses a package whose other parts changed, lost a part, or
// does not open the pane.
func TestAddTaskPaneReadbackRefusesAPackageItDidNotMean(t *testing.T) {
	file := writePackage(t, deckParts())
	plan, err := planTaskPane(file, testPane)
	if err != nil {
		t.Fatal(err)
	}
	good := filepath.Join(t.TempDir(), "good.pptx")
	output, err := os.Create(good)
	if err != nil {
		t.Fatal(err)
	}
	if err := plan.write(t.Context(), output); err != nil {
		t.Fatal(err)
	}
	output.Close()
	if err := plan.verify(good, testPane); err != nil {
		t.Fatalf("the written package = %v", err)
	}
	written := readPackage(t, good)
	for name, tamper := range map[string]func(map[string]string){
		"a part changed": func(parts map[string]string) { parts["ppt/slides/slide1.xml"] += " " },
		"a part lost":    func(parts map[string]string) { delete(parts, "ppt/theme/theme1.xml") },
		"no pane": func(parts map[string]string) {
			parts["ppt/webextensions/taskpanes.xml"] = strings.Replace(parts["ppt/webextensions/taskpanes.xml"], `visibility="1"`, `visibility="0"`, 1)
		},
	} {
		parts := map[string]string{}
		for key, value := range written {
			parts[key] = value
		}
		tamper(parts)
		bad := writePackage(t, parts)
		if err := plan.verify(bad, testPane); err == nil {
			t.Errorf("%s: the readback accepted it", name)
		}
	}
}
