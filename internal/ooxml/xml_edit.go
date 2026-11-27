package ooxml

import (
	"archive/zip"
	"bytes"
	"context"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"slices"
	"strings"

	"officeroutines/internal/staging"
)

type xmlEdit struct {
	start, end  int64
	replacement string
}

// XML offsets belong to the uncompressed part. The replacement keeps the
// bytes and namespace prefixes of every element outside the edited ranges.
func writeEditedXML(ctx context.Context, entry *zip.File, writer io.Writer, edits []xmlEdit) error {
	reader, err := entry.Open()
	if err != nil {
		return err
	}
	defer reader.Close()
	var offset int64
	for _, edit := range edits {
		if err := ctx.Err(); err != nil {
			return err
		}
		if edit.start < offset || edit.end < edit.start {
			return fmt.Errorf("overlapping edits to %s", entry.Name)
		}
		if _, err := io.CopyN(writer, reader, edit.start-offset); err != nil {
			return err
		}
		if _, err := io.CopyN(io.Discard, reader, edit.end-edit.start); err != nil {
			return err
		}
		if _, err := io.WriteString(writer, edit.replacement); err != nil {
			return err
		}
		offset = edit.end
	}
	_, err = io.Copy(writer, reader)
	return err
}

func qualified(name xml.Name) string {
	if name.Space == "" {
		return name.Local
	}
	return name.Space + ":" + name.Local
}

func xmlTag(tag xml.StartElement, closed bool) string {
	var result strings.Builder
	result.WriteString("<" + qualified(tag.Name))
	for _, attr := range tag.Attr {
		result.WriteString(" " + qualified(attr.Name) + "=\"")
		_ = xml.EscapeText(&result, []byte(attr.Value))
		result.WriteByte('"')
	}
	if closed {
		result.WriteByte('/')
	}
	result.WriteByte('>')
	return result.String()
}

func setXMLAttribute(tag *xml.StartElement, local, value string) {
	for i := range tag.Attr {
		if tag.Attr[i].Name == (xml.Name{Local: local}) {
			tag.Attr[i].Value = value
			return
		}
	}
	tag.Attr = append(tag.Attr, xml.Attr{Name: xml.Name{Local: local}, Value: value})
}

type metadataEdit struct {
	before string
	tag    *xml.StartElement
	text   *string
	remove bool
}

// editMetadata uses raw tokens so rewriting a start tag preserves its prefix.
func editMetadata(entry *zip.File, transform func(xml.Token, int) metadataEdit) ([]xmlEdit, error) {
	if entry == nil || entry.UncompressedSize64 > staging.RecordBytes {
		return nil, fmt.Errorf("missing or oversized workbook metadata")
	}
	reader, err := entry.Open()
	if err != nil {
		return nil, err
	}
	defer reader.Close()
	content, err := io.ReadAll(reader)
	if err != nil {
		return nil, err
	}
	d := xml.NewDecoder(bytes.NewReader(content))
	var edits []xmlEdit
	depth := 0
	for {
		start := d.InputOffset()
		token, err := d.RawToken()
		if errors.Is(err, io.EOF) {
			return edits, nil
		}
		if err != nil {
			return nil, err
		}
		end := d.InputOffset()
		if _, ended := token.(xml.EndElement); ended {
			depth--
		}
		edit := transform(token, depth)
		if edit.before != "" {
			edits = append(edits, xmlEdit{start, start, edit.before})
		}
		if edit.remove || edit.text != nil {
			if err := skipRawElement(d, nil); err != nil {
				return nil, err
			}
			var replacement strings.Builder
			if edit.text != nil {
				replacement.WriteString(xmlTag(*edit.tag, false))
				_ = xml.EscapeText(&replacement, []byte(*edit.text))
				replacement.WriteString("</" + qualified(edit.tag.Name) + ">")
			}
			edits = append(edits, xmlEdit{start, d.InputOffset(), replacement.String()})
			continue
		}
		if edit.tag != nil {
			closed := bytes.HasSuffix(content[start:end], []byte("/>"))
			edits = append(edits, xmlEdit{start, end, xmlTag(*edit.tag, closed)})
		}
		if _, opened := token.(xml.StartElement); opened {
			depth++
		}
	}
}

// skipRawElement consumes a start token's children, including its end.
func skipRawElement(d *xml.Decoder, input *staging.RecordReader) error {
	for depth := 1; depth > 0; {
		if input != nil {
			input.Reset()
		}
		token, err := d.RawToken()
		if err != nil {
			return err
		}
		switch token.(type) {
		case xml.StartElement:
			depth++
		case xml.EndElement:
			depth--
		}
	}
	return nil
}

func writeEditedWorkbook(ctx context.Context, doc *document, destination io.Writer, parts map[string][]xmlEdit, removed map[string]bool) (err error) {
	archive := zip.NewWriter(destination)
	defer func() { err = errors.Join(err, archive.Close()) }()
	return writeOfficeParts(ctx, archive, doc, parts, removed)
}

func writeOfficeParts(ctx context.Context, archive *zip.Writer, doc *document, parts map[string][]xmlEdit, removed map[string]bool) error {
	names := make([]string, 0, len(doc.parts))
	for name := range doc.parts {
		names = append(names, name)
	}
	slices.Sort(names)
	for _, name := range names {
		if err := ctx.Err(); err != nil {
			return err
		}
		if removed[name] {
			continue
		}
		entry := doc.parts[name]
		edits := parts[name]
		if len(edits) == 0 {
			if err := archive.Copy(entry); err != nil {
				return err
			}
			continue
		}
		if err := writeOfficePart(ctx, archive, entry, name, edits); err != nil {
			return fmt.Errorf("write %s: %w", name, err)
		}
	}
	return nil
}

func writeOfficePart(ctx context.Context, archive *zip.Writer, source *zip.File, name string, edits []xmlEdit) error {
	writer, err := archive.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Deflate})
	if err != nil {
		return err
	}
	return writeEditedXML(ctx, source, writer, edits)
}
