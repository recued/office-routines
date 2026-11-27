package ooxml

import (
	"bytes"
	"crypto/sha256"
	"fmt"
	"io"
	"strconv"
	"strings"
)

type excelImageIndex struct {
	metadata struct {
		Types []struct {
			Name string `xml:"name,attr"`
		} `xml:"metadataTypes>metadataType"`
		Future []struct {
			Name   string `xml:"name,attr"`
			Blocks []struct {
				Link *struct {
					Index *int `xml:"i,attr"`
				} `xml:"extLst>ext>rvb"`
			} `xml:"bk"`
		} `xml:"futureMetadata"`
		Values []struct {
			Records []struct {
				Type  int  `xml:"t,attr"`
				Index *int `xml:"v,attr"`
			} `xml:"rc"`
		} `xml:"valueMetadata>bk"`
	}
	data struct {
		Values []struct {
			Structure *int     `xml:"s,attr"`
			Fields    []string `xml:"v"`
		} `xml:"rv"`
	}
	structure struct {
		Types []struct {
			Type string `xml:"t,attr"`
			Keys []struct {
				Name string `xml:"n,attr"`
			} `xml:"k"`
		} `xml:"s"`
	}
	references struct {
		Images []struct {
			ID string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
		} `xml:"rel"`
	}
	links relationships
}

func (book *Workbook) readCellImages() (*excelImageIndex, error) {
	index := &excelImageIndex{}
	for _, part := range []struct {
		kind string
		into any
	}{
		{"/sheetMetadata", &index.metadata},
		{"/rdRichValue", &index.data},
		{"/rdRichValueStructure", &index.structure},
		{"/richValueRel", &index.references},
	} {
		var target string
		for _, link := range book.links {
			if strings.HasSuffix(link.kind, part.kind) {
				if target != "" {
					return nil, fmt.Errorf("multiple workbook relationships for %s", part.kind)
				}
				target = link.part
			}
		}
		if target == "" {
			return nil, fmt.Errorf("missing workbook relationship for %s", part.kind)
		}
		if err := book.doc.decode(target, part.into); err != nil {
			return nil, err
		}
		if part.kind == "/richValueRel" {
			links, err := book.doc.relationships(target)
			if err != nil {
				return nil, err
			}
			index.links = links
		}
	}
	return index, nil
}

func (index *excelImageIndex) richValue(vm int) (int, error) {
	if vm < 1 || vm > len(index.metadata.Values) {
		return 0, fmt.Errorf("invalid cell value metadata index")
	}
	for _, record := range index.metadata.Values[vm-1].Records {
		if record.Type < 1 || record.Type > len(index.metadata.Types) ||
			index.metadata.Types[record.Type-1].Name != "XLRICHVALUE" {
			continue
		}
		for _, group := range index.metadata.Future {
			if group.Name != "XLRICHVALUE" {
				continue
			}
			if record.Index == nil || *record.Index < 0 || *record.Index >= len(group.Blocks) {
				return 0, fmt.Errorf("invalid rich value metadata index")
			}
			link := group.Blocks[*record.Index].Link
			if link == nil || link.Index == nil || *link.Index < 0 || *link.Index >= len(index.data.Values) {
				return 0, fmt.Errorf("invalid rich value index")
			}
			return *link.Index, nil
		}
	}
	return 0, fmt.Errorf("cell value metadata has no rich value link")
}

func (index *excelImageIndex) imagePart(vm int) (string, error) {
	value, err := index.richValue(vm)
	if err != nil {
		return "", err
	}
	rich := index.data.Values[value]
	if rich.Structure == nil || *rich.Structure < 0 || *rich.Structure >= len(index.structure.Types) {
		return "", fmt.Errorf("invalid rich value structure")
	}
	structure := index.structure.Types[*rich.Structure]
	if structure.Type != "_localImage" || len(structure.Keys) != len(rich.Fields) {
		return "", fmt.Errorf("cell rich value is not an embedded image")
	}
	for i, key := range structure.Keys {
		if key.Name != "_rvRel:LocalImageIdentifier" {
			continue
		}
		offset, err := strconv.Atoi(rich.Fields[i])
		if err != nil || offset < 0 || offset >= len(index.references.Images) {
			return "", fmt.Errorf("invalid embedded image reference index")
		}
		link, ok := index.links[index.references.Images[offset].ID]
		if !ok || !strings.HasSuffix(link.kind, "/image") {
			return "", fmt.Errorf("missing embedded image part")
		}
		return link.part, nil
	}
	return "", fmt.Errorf("missing embedded image identifier")
}

// CheckCellImage follows the cell's rich value metadata to its embedded media.
func (book *Workbook) CheckCellImage(cell ExcelCell, size int64, digest [sha256.Size]byte) error {
	if cell.Type != "e" || cell.Formula != nil || cell.ValueMetadata < 1 {
		return fmt.Errorf("saved cell has no image value")
	}
	if book.images == nil {
		index, err := book.readCellImages()
		if err != nil {
			return err
		}
		book.images = index
	}
	part, err := book.images.imagePart(cell.ValueMetadata)
	if err != nil {
		return err
	}
	member := book.doc.parts[part]
	if member.UncompressedSize64 != uint64(size) {
		return fmt.Errorf("saved image size differs from the input")
	}
	reader, err := member.Open()
	if err != nil {
		return err
	}
	defer reader.Close()
	actual := sha256.New()
	count, err := io.Copy(actual, io.LimitReader(reader, size+1))
	if err != nil {
		return err
	}
	if count != size || !bytes.Equal(actual.Sum(nil), digest[:]) {
		return fmt.Errorf("saved image bytes differ from the input")
	}
	return nil
}
