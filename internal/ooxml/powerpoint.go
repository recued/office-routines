package ooxml

import (
	"cmp"
	"encoding/xml"
	"fmt"
	"slices"
	"strconv"
	"strings"
)

const drawingNS = "http://schemas.openxmlformats.org/drawingml/2006/main"
const presentationNS = "http://schemas.openxmlformats.org/presentationml/2006/main"
const presentationPart = "ppt/presentation.xml"
const officeRelationshipNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

type PowerPoint struct {
	Slides []Slide
	Charts []Chart
}

type Slide struct {
	Text   []string
	frames []graphicFrame
}

type Chart struct {
	Slide      int
	ID         int
	Name       string
	Title      string
	Series     []Series
	components []string
	part       string
}

type Series struct {
	Name       string
	Categories []string
	Values     []string
}

type graphicFrame struct {
	Properties struct {
		ID   int    `xml:"id,attr"`
		Name string `xml:"name,attr"`
	} `xml:"nvGraphicFramePr>cNvPr"`
	Chart struct {
		Ref string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
	} `xml:"graphic>graphicData>chart"`
}

func ReadPowerPoint(path string) (PowerPoint, error) {
	var result PowerPoint
	doc, err := open(path)
	if err != nil {
		return result, err
	}
	defer doc.file.Close()
	slides, err := doc.presentationSlides()
	if err != nil {
		return result, err
	}
	for i, reference := range slides {
		part := reference.part
		var slide Slide
		if err := doc.decode(part, &slide); err != nil {
			return result, err
		}
		result.Slides = append(result.Slides, slide)
		if len(slide.frames) == 0 {
			continue
		}
		refs, err := doc.relationships(part)
		if err != nil {
			return result, err
		}
		for _, frame := range slide.frames {
			chartPart, err := refs.target(frame.Chart.Ref)
			if err != nil {
				return result, err
			}
			chart := Chart{Slide: i + 1, ID: frame.Properties.ID, Name: frame.Properties.Name, part: chartPart}
			if err := doc.readChart(chartPart, &chart); err != nil {
				return result, err
			}
			result.Charts = append(result.Charts, chart)
		}
	}
	return result, nil
}

type slideReference struct {
	id   uint32
	rel  string
	part string
}

func (reference *slideReference) UnmarshalXML(decoder *xml.Decoder, start xml.StartElement) error {
	id, _ := strconv.ParseUint(attribute(start, "", "id"), 10, 32)
	reference.id = uint32(id)
	reference.rel = attribute(start, officeRelationshipNS, "id")
	return decoder.Skip()
}

func (doc *document) presentationSlides() ([]slideReference, error) {
	var metadata struct {
		XMLName xml.Name         `xml:"http://schemas.openxmlformats.org/presentationml/2006/main presentation"`
		Slides  []slideReference `xml:"sldIdLst>sldId"`
	}
	if err := doc.decode(presentationPart, &metadata); err != nil {
		return nil, err
	}
	links, err := doc.relationships(presentationPart)
	if err != nil {
		return nil, err
	}
	for i := range metadata.Slides {
		part, err := links.target(metadata.Slides[i].rel)
		if err != nil {
			return nil, err
		}
		metadata.Slides[i].part = part
	}
	return metadata.Slides, nil
}

func (slide *Slide) UnmarshalXML(decoder *xml.Decoder, start xml.StartElement) error {
	depth := 1
	for depth > 0 {
		token, err := decoder.Token()
		if err != nil {
			return err
		}
		switch node := token.(type) {
		case xml.StartElement:
			switch {
			case node.Name.Space == drawingNS && node.Name.Local == "t":
				var text string
				if err := decoder.DecodeElement(&text, &node); err != nil {
					return err
				}
				slide.Text = append(slide.Text, text)
				continue
			case node.Name.Space == presentationNS && node.Name.Local == "graphicFrame":
				var frame graphicFrame
				if err := decoder.DecodeElement(&frame, &node); err != nil {
					return err
				}
				if frame.Chart.Ref != "" {
					slide.frames = append(slide.frames, frame)
				}
				continue
			}
			depth++
		case xml.EndElement:
			depth--
		}
	}
	return nil
}

type seriesXML struct {
	Tx struct {
		Text  string  `xml:"v"`
		Cache []point `xml:"strRef>strCache>pt"`
	} `xml:"tx"`
	Categories vector `xml:"cat"`
	Values     vector `xml:"val"`
}

type vector struct {
	StringLiteral  []point `xml:"strLit>pt"`
	StringCache    []point `xml:"strRef>strCache>pt"`
	NumericLiteral []point `xml:"numLit>pt"`
	NumericCache   []point `xml:"numRef>numCache>pt"`
}

type point struct {
	Index int    `xml:"idx,attr"`
	Text  string `xml:"v"`
}

func (data vector) points() []string {
	for _, points := range [][]point{data.StringLiteral, data.StringCache, data.NumericLiteral, data.NumericCache} {
		if len(points) == 0 {
			continue
		}
		p := slices.Clone(points)
		slices.SortFunc(p, func(a, b point) int { return cmp.Compare(a.Index, b.Index) })
		values := make([]string, len(p))
		for i, point := range p {
			if point.Index != i {
				return nil
			}
			values[i] = point.Text
		}
		return values
	}
	return nil
}

func (doc *document) readChart(part string, result *Chart) error {
	var data struct {
		Title []string `xml:"chart>title>tx>rich>p>r>t"`
		Plot  struct {
			Elements []struct {
				XMLName xml.Name
				Series  []seriesXML `xml:"ser"`
			} `xml:",any"`
		} `xml:"chart>plotArea"`
	}
	if err := doc.decode(part, &data); err != nil {
		return err
	}
	result.Title = strings.Join(data.Title, "")
	for _, element := range data.Plot.Elements {
		if len(element.Series) == 0 {
			continue
		}
		result.components = append(result.components, element.XMLName.Local)
		for _, series := range element.Series {
			name := series.Tx.Text
			if name == "" && len(series.Tx.Cache) > 0 {
				name = series.Tx.Cache[0].Text
			}
			result.Series = append(result.Series, Series{
				Name: name, Categories: series.Categories.points(), Values: series.Values.points(),
			})
		}
	}
	return nil
}

func (book *PowerPoint) Chart(name string) (*Chart, error) {
	var found *Chart
	for i, chart := range book.Charts {
		if chart.Name == name {
			if found != nil {
				return nil, fmt.Errorf("PowerPoint chart name %q is ambiguous", name)
			}
			found = &book.Charts[i]
		}
	}
	if found == nil || found.ID <= 0 {
		return nil, fmt.Errorf("PowerPoint chart %q is missing or lacks a shape ID", name)
	}
	return found, nil
}

func (chart *Chart) NamedSeries(name string) (int, *Series, error) {
	found := -1
	for i, series := range chart.Series {
		if series.Name == name {
			if found >= 0 {
				return 0, nil, fmt.Errorf("PowerPoint series %q is ambiguous", name)
			}
			found = i
		}
	}
	if found < 0 {
		return 0, nil, fmt.Errorf("PowerPoint series %q is missing", name)
	}
	return found + 1, &chart.Series[found], nil
}
