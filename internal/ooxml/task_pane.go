package ooxml

import (
	"archive/zip"
	"bytes"
	"context"
	"crypto/rand"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"regexp"
	"strconv"
	"strings"
)

// TaskPane names an add-in the way a document refers to it: its manifest's
// Id and Version.
type TaskPane struct {
	ID      string `json:"id"`
	Version string `json:"version"`
}

const (
	officeDocumentLink   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
	taskPanesLink        = "http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes"
	webExtensionLink     = "http://schemas.microsoft.com/office/2011/relationships/webextension"
	taskPanesContent     = "application/vnd.ms-office.webextensiontaskpanes+xml"
	webExtensionContent  = "application/vnd.ms-office.webextension+xml"
	relationshipsSpace   = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	webExtensionSpace    = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11"
	taskPanesSpace       = "http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"
	packageLinksSpace    = "http://schemas.openxmlformats.org/package/2006/relationships"
	contentTypesPartName = "[Content_Types].xml"
	rootLinksPartName    = "_rels/.rels"
)

var (
	addInID      = regexp.MustCompile(`^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$`)
	addInVersion = regexp.MustCompile(`^[0-9]{1,5}(\.[0-9]{1,5}){0,3}$`)
)

// OpensTaskPane reports whether Office opens the add-in's pane with the
// package at file: a visible task pane that refers to the add-in.
func OpensTaskPane(file string, pane TaskPane) (bool, error) {
	plan, err := planTaskPane(file, pane)
	if err != nil {
		return false, err
	}
	return plan.opens, nil
}

// AddTaskPane makes Office open the add-in's pane when it opens the package
// at file, as Office does for a pane that was open when a document was
// saved: a visible task pane referring to the add-in as a sideloaded
// (developer) add-in. It rewrites file in place, leaving every other part
// as it was, and reports false for a package that already opens the pane.
func AddTaskPane(ctx context.Context, file string, pane TaskPane) (bool, error) {
	plan, err := planTaskPane(file, pane)
	if err != nil || plan.opens {
		return false, err
	}
	temporary, err := os.CreateTemp(filepath.Dir(file), ".ofrt-pane-*")
	if err != nil {
		return false, err
	}
	defer os.Remove(temporary.Name())
	if err := errors.Join(plan.write(ctx, temporary), temporary.Close()); err != nil {
		return false, err
	}
	if err := plan.verify(temporary.Name(), pane); err != nil {
		return false, fmt.Errorf("the package with the OfficeRoutines pane did not read back as written: %w", err)
	}
	if err := os.Rename(temporary.Name(), file); err != nil {
		return false, err
	}
	return true, nil
}

// paneChange is what AddTaskPane writes: replaced parts, new parts after the
// existing ones, and the original package to copy the rest from.
type paneChange struct {
	source   string
	opens    bool
	replaced map[string][]byte
	added    []addedPart
}

type addedPart struct {
	name    string
	content []byte
}

func planTaskPane(file string, pane TaskPane) (*paneChange, error) {
	if !addInID.MatchString(pane.ID) || !addInVersion.MatchString(pane.Version) {
		return nil, fmt.Errorf("the add-in manifest has no usable Id and Version")
	}
	doc, err := open(file)
	if err != nil {
		return nil, err
	}
	defer doc.file.Close()
	plan := &paneChange{source: file, replaced: map[string][]byte{}}
	rootLinks, err := doc.read(rootLinksPartName)
	if err != nil {
		return nil, err
	}
	var root packageLinks
	if err := xml.Unmarshal(rootLinks, &root); err != nil {
		return nil, fmt.Errorf("decode %s: %w", rootLinksPartName, err)
	}
	main, panes := "", ""
	for _, link := range root.Items {
		switch link.Kind {
		case officeDocumentLink:
			main = strings.TrimPrefix(link.Target, "/")
		case taskPanesLink:
			panes = strings.TrimPrefix(link.Target, "/")
		}
	}
	if main == "" || !strings.Contains(main, "/") {
		return nil, fmt.Errorf("the package names no main document part")
	}
	folder := path.Join(path.Dir(main), "webextensions")
	types, err := doc.read(contentTypesPartName)
	if err != nil {
		return nil, err
	}
	if panes == "" {
		panes = path.Join(folder, "taskpanes.xml")
		if _, taken := doc.parts[panes]; taken {
			return nil, fmt.Errorf("%s exists but the package does not list it", panes)
		}
		if _, taken := doc.parts[relationshipPart(panes)]; taken {
			return nil, fmt.Errorf("%s exists but the package does not list its task panes", relationshipPart(panes))
		}
		extension := freeExtension(doc, folder)
		plan.added = []addedPart{
			{panes, []byte(xml.Header + `<wetp:taskpanes xmlns:wetp="` + taskPanesSpace + `">` + paneEntry("wetp", "rId1", 1) + `</wetp:taskpanes>`)},
			{relationshipPart(panes), []byte(xml.Header + `<Relationships xmlns="` + packageLinksSpace + `">` +
				linkEntry("", "rId1", webExtensionLink, path.Base(extension)) + `</Relationships>`)},
			{extension, webExtension(pane)},
		}
		if plan.replaced[rootLinksPartName], err = appendChild(rootLinks, func(prefix string) string {
			return linkEntry(prefix, freeLinkID(root.Items), taskPanesLink, panes)
		}); err != nil {
			return nil, err
		}
		if plan.replaced[contentTypesPartName], err = appendChild(types, func(prefix string) string {
			return override(prefix, panes, taskPanesContent) + override(prefix, extension, webExtensionContent)
		}); err != nil {
			return nil, err
		}
		return plan, nil
	}
	return plan, plan.extendTaskPanes(doc, panes, folder, types, pane)
}

// extendTaskPanes shows this add-in's pane when the package already has task
// panes: it turns a hidden one for the add-in visible, or adds a pane.
func (plan *paneChange) extendTaskPanes(doc *document, panes, folder string, types []byte, pane TaskPane) error {
	content, err := doc.read(panes)
	if err != nil {
		return err
	}
	var listed struct {
		Panes []struct {
			Visible string `xml:"visibility,attr"`
			Ref     struct {
				ID string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
			} `xml:"webextensionref"`
		} `xml:"taskpane"`
	}
	if err := xml.Unmarshal(content, &listed); err != nil {
		return fmt.Errorf("decode %s: %w", panes, err)
	}
	linksPart := relationshipPart(panes)
	links := packageLinks{}
	linkContent, err := doc.read(linksPart)
	if err != nil && !errors.Is(err, errMissingPart) {
		return err
	}
	if err == nil {
		if err := xml.Unmarshal(linkContent, &links); err != nil {
			return fmt.Errorf("decode %s: %w", linksPart, err)
		}
	}
	for index, listedPane := range listed.Panes {
		target := ""
		for _, link := range links.Items {
			if link.ID != listedPane.Ref.ID || link.Kind != webExtensionLink {
				continue
			}
			if strings.HasPrefix(link.Target, "/") {
				target = strings.TrimPrefix(link.Target, "/")
			} else {
				target = path.Join(path.Dir(panes), link.Target)
			}
		}
		if target == "" || !refersTo(doc, target, pane) {
			continue
		}
		if listedPane.Visible == "1" {
			plan.opens = true
			return nil
		}
		visible, err := showPane(content, index)
		if err != nil {
			return err
		}
		plan.replaced[panes] = visible
		return nil
	}
	extension := freeExtension(doc, folder)
	id := freeLinkID(links.Items)
	target, err := relativeTarget(path.Dir(panes), extension)
	if err != nil {
		return err
	}
	if plan.replaced[panes], err = appendChild(content, func(prefix string) string {
		return paneEntry(prefix, id, len(listed.Panes)+1)
	}); err != nil {
		return err
	}
	if linkContent == nil {
		plan.added = append(plan.added, addedPart{linksPart, []byte(xml.Header + `<Relationships xmlns="` + packageLinksSpace + `">` +
			linkEntry("", id, webExtensionLink, target) + `</Relationships>`)})
	} else if plan.replaced[linksPart], err = appendChild(linkContent, func(prefix string) string {
		return linkEntry(prefix, id, webExtensionLink, target)
	}); err != nil {
		return err
	}
	plan.added = append(plan.added, addedPart{extension, webExtension(pane)})
	plan.replaced[contentTypesPartName], err = appendChild(types, func(prefix string) string {
		return override(prefix, extension, webExtensionContent)
	})
	return err
}

func (plan *paneChange) write(ctx context.Context, destination io.Writer) (err error) {
	source, err := zip.OpenReader(plan.source)
	if err != nil {
		return err
	}
	defer source.Close()
	archive := zip.NewWriter(destination)
	defer func() { err = errors.Join(err, archive.Close()) }()
	for _, entry := range source.File {
		if err := ctx.Err(); err != nil {
			return err
		}
		content, replace := plan.replaced[entry.Name]
		if !replace {
			if err := archive.Copy(entry); err != nil {
				return err
			}
			continue
		}
		if err := writePart(archive, entry.Name, content); err != nil {
			return err
		}
	}
	for _, part := range plan.added {
		if err := writePart(archive, part.name, part.content); err != nil {
			return err
		}
	}
	return nil
}

// verify reads the new package back: every part it did not change is the
// original's, the parts it wrote parse, and the package opens the pane.
func (plan *paneChange) verify(file string, pane TaskPane) error {
	before, err := zip.OpenReader(plan.source)
	if err != nil {
		return err
	}
	defer before.Close()
	after, err := zip.OpenReader(file)
	if err != nil {
		return err
	}
	defer after.Close()
	written := map[string]*zip.File{}
	for _, entry := range after.File {
		written[entry.Name] = entry
	}
	for _, entry := range before.File {
		copied, ok := written[entry.Name]
		if !ok {
			return fmt.Errorf("%s is missing", entry.Name)
		}
		if _, replaced := plan.replaced[entry.Name]; !replaced &&
			(copied.CRC32 != entry.CRC32 || copied.UncompressedSize64 != entry.UncompressedSize64) {
			return fmt.Errorf("%s changed", entry.Name)
		}
	}
	for name := range plan.replaced {
		if err := parses(written[name]); err != nil {
			return fmt.Errorf("%s: %w", name, err)
		}
	}
	for _, part := range plan.added {
		if err := parses(written[part.name]); err != nil {
			return fmt.Errorf("%s: %w", part.name, err)
		}
	}
	if len(after.File) != len(before.File)+len(plan.added) {
		return fmt.Errorf("the package holds %d parts, not %d", len(after.File), len(before.File)+len(plan.added))
	}
	check, err := planTaskPane(file, pane)
	if err != nil {
		return err
	}
	if !check.opens {
		return fmt.Errorf("the package does not open the pane")
	}
	return nil
}

func writePart(archive *zip.Writer, name string, content []byte) error {
	writer, err := archive.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Deflate})
	if err != nil {
		return err
	}
	_, err = writer.Write(content)
	return err
}

func parses(entry *zip.File) error {
	if entry == nil {
		return fmt.Errorf("missing")
	}
	reader, err := entry.Open()
	if err != nil {
		return err
	}
	defer reader.Close()
	decoder := xml.NewDecoder(reader)
	for {
		if _, err := decoder.Token(); err == io.EOF {
			return nil
		} else if err != nil {
			return err
		}
	}
}

var errMissingPart = errors.New("missing Office part")

func (doc *document) read(name string) ([]byte, error) {
	entry, ok := doc.parts[name]
	if !ok {
		return nil, fmt.Errorf("%w %s", errMissingPart, name)
	}
	reader, err := entry.Open()
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	return io.ReadAll(io.LimitReader(reader, 8<<20))
}

// refersTo reports whether a web extension part names the add-in.
func refersTo(doc *document, part string, pane TaskPane) bool {
	content, err := doc.read(part)
	if err != nil {
		return false
	}
	var extension struct {
		Reference struct {
			ID string `xml:"id,attr"`
		} `xml:"reference"`
	}
	if xml.Unmarshal(content, &extension) != nil {
		return false
	}
	return strings.EqualFold(strings.Trim(extension.Reference.ID, "{}"), pane.ID)
}

func webExtension(pane TaskPane) []byte {
	var id [16]byte
	_, _ = rand.Read(id[:])
	id[6] = id[6]&0x0f | 0x40
	id[8] = id[8]&0x3f | 0x80
	instance := strings.ToUpper(fmt.Sprintf("%x-%x-%x-%x-%x", id[0:4], id[4:6], id[6:8], id[8:10], id[10:16]))
	return []byte(xml.Header + `<we:webextension xmlns:we="` + webExtensionSpace + `" id="{` + instance + `}">` +
		`<we:reference id="` + pane.ID + `" version="` + pane.Version + `" store="developer" storeType="Registry"/>` +
		`<we:alternateReferences/><we:properties/><we:bindings/><we:snapshot xmlns:r="` + relationshipsSpace + `"/></we:webextension>`)
}

func paneEntry(prefix, link string, row int) string {
	element := qualifiedName(prefix, "taskpane")
	return `<` + element + ` dockstate="right" visibility="1" width="350" row="` + strconv.Itoa(row) + `">` +
		`<` + qualifiedName(prefix, "webextensionref") + ` xmlns:r="` + relationshipsSpace + `" r:id="` + link + `"/></` + element + `>`
}

func linkEntry(prefix, id, kind, target string) string {
	return `<` + qualifiedName(prefix, "Relationship") + ` Id="` + id + `" Type="` + kind + `" Target="` + target + `"/>`
}

func override(prefix, part, contentType string) string {
	return `<` + qualifiedName(prefix, "Override") + ` PartName="/` + part + `" ContentType="` + contentType + `"/>`
}

func qualifiedName(prefix, local string) string {
	if prefix == "" {
		return local
	}
	return prefix + ":" + local
}

// freeExtension names a web extension part the package does not hold yet.
func freeExtension(doc *document, folder string) string {
	for number := 1; ; number++ {
		name := path.Join(folder, "webextension"+strconv.Itoa(number)+".xml")
		if _, taken := doc.parts[name]; !taken {
			return name
		}
	}
}

func freeLinkID(links []packageLink) string {
	taken := map[string]bool{}
	for _, link := range links {
		taken[link.ID] = true
	}
	for number := 1; ; number++ {
		if id := "rId" + strconv.Itoa(number); !taken[id] {
			return id
		}
	}
}

func relativeTarget(from, to string) (string, error) {
	relative, err := filepath.Rel(filepath.FromSlash("/"+from), filepath.FromSlash("/"+to))
	if err != nil {
		return "", err
	}
	return filepath.ToSlash(relative), nil
}

// appendChild inserts a child before the root element's end tag, written
// with the root's own prefix.
func appendChild(content []byte, child func(prefix string) string) ([]byte, error) {
	decoder := xml.NewDecoder(bytes.NewReader(content))
	for {
		token, err := decoder.RawToken()
		if err != nil {
			return nil, fmt.Errorf("find the root element: %w", err)
		}
		start, ok := token.(xml.StartElement)
		if !ok {
			continue
		}
		name := qualifiedName(start.Name.Space, start.Name.Local)
		end := []byte("</" + name + ">")
		if at := bytes.LastIndex(content, end); at >= 0 {
			return slicesJoin(content[:at], []byte(child(start.Name.Space)), content[at:]), nil
		}
		// A root written as an empty element: <Relationships .../>.
		offset := int(decoder.InputOffset())
		if offset >= 2 && bytes.Equal(content[offset-2:offset], []byte("/>")) {
			return slicesJoin(content[:offset-2], []byte(">"+child(start.Name.Space)), end, content[offset:]), nil
		}
		return nil, fmt.Errorf("the root element %s has no end tag", name)
	}
}

// showPane sets visibility="1" on the index'th task pane element.
func showPane(content []byte, index int) ([]byte, error) {
	decoder := xml.NewDecoder(bytes.NewReader(content))
	seen := -1
	for {
		before := int(decoder.InputOffset())
		token, err := decoder.RawToken()
		if err != nil {
			return nil, fmt.Errorf("find task pane %d: %w", index+1, err)
		}
		start, ok := token.(xml.StartElement)
		if !ok || start.Name.Local != "taskpane" {
			continue
		}
		if seen++; seen != index {
			continue
		}
		after := int(decoder.InputOffset())
		tag := content[before:after]
		visibility := regexp.MustCompile(`\svisibility="[^"]*"`)
		edited := visibility.ReplaceAll(tag, []byte(` visibility="1"`))
		if bytes.Equal(edited, tag) {
			closing := len(tag) - 1
			if bytes.HasSuffix(tag, []byte("/>")) {
				closing--
			}
			edited = slicesJoin(tag[:closing], []byte(` visibility="1"`), tag[closing:])
		}
		return slicesJoin(content[:before], edited, content[after:]), nil
	}
}

func slicesJoin(pieces ...[]byte) []byte {
	return bytes.Join(pieces, nil)
}
