// Package ooxml reads the saved Office parts used to locate and check job outputs.
package ooxml

import (
	"archive/zip"
	"encoding/xml"
	"fmt"
	"path"
	"strings"
)

type document struct {
	file        *zip.ReadCloser
	parts       map[string]*zip.File
	decodeLimit uint64
}

func open(name string) (*document, error) {
	file, err := zip.OpenReader(name)
	if err != nil {
		return nil, err
	}
	doc, err := indexParts(file.File)
	if err != nil {
		file.Close()
		return nil, err
	}
	doc.file = file
	return doc, nil
}

func indexParts(files []*zip.File) (*document, error) {
	parts := make(map[string]*zip.File, len(files))
	for _, part := range files {
		if _, known := parts[part.Name]; known {
			return nil, fmt.Errorf("duplicate Office part %q", part.Name)
		}
		parts[part.Name] = part
	}
	return &document{parts: parts}, nil
}

func (doc *document) decode(part string, value any) error {
	member, ok := doc.parts[part]
	if !ok {
		return fmt.Errorf("missing Office part %s", part)
	}
	if doc.decodeLimit > 0 && member.UncompressedSize64 > doc.decodeLimit {
		return fmt.Errorf("Office metadata part %s exceeds %d bytes", part, doc.decodeLimit)
	}
	file, err := member.Open()
	if err != nil {
		return err
	}
	defer file.Close()
	if err := xml.NewDecoder(file).Decode(value); err != nil {
		return fmt.Errorf("decode %s: %w", part, err)
	}
	return nil
}

type relationship struct {
	part string
	kind string
}

type relationships map[string]relationship

type packageLink struct {
	ID     string `xml:"Id,attr"`
	Kind   string `xml:"Type,attr"`
	Target string `xml:"Target,attr"`
	Mode   string `xml:"TargetMode,attr,omitempty"`
}

type packageLinks struct {
	XMLName xml.Name
	Items   []packageLink `xml:"Relationship"`
}

func relationshipPart(part string) string {
	if part == "" {
		return "_rels/.rels"
	}
	return path.Join(path.Dir(part), "_rels", path.Base(part)+".rels")
}

func (doc *document) relationships(part string) (relationships, error) {
	rels := relationshipPart(part)
	var data packageLinks
	if err := doc.decode(rels, &data); err != nil {
		return nil, err
	}
	targets := make(relationships, len(data.Items))
	for _, item := range data.Items {
		if item.Mode == "External" {
			continue
		}
		target := item.localTarget(part)
		if _, ok := doc.parts[target]; ok {
			if _, duplicate := targets[item.ID]; duplicate {
				return nil, fmt.Errorf("duplicate relationship %q in %s", item.ID, rels)
			}
			targets[item.ID] = relationship{part: target, kind: item.Kind}
		}
	}
	return targets, nil
}

func (link packageLink) localTarget(owner string) string {
	if strings.HasPrefix(link.Target, "/") {
		return path.Clean(strings.TrimPrefix(link.Target, "/"))
	}
	return path.Join(path.Dir(owner), link.Target)
}

func (rels relationships) target(id string) (string, error) {
	link, ok := rels[id]
	if !ok {
		return "", fmt.Errorf("missing internal target for relationship %q", id)
	}
	return link.part, nil
}

func attribute(element xml.StartElement, namespace, name string) string {
	for _, attr := range element.Attr {
		if attr.Name.Space == namespace && attr.Name.Local == name {
			return attr.Value
		}
	}
	return ""
}
