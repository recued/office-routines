package jobs

import (
	"context"
	"encoding/json"
	"fmt"
	"path/filepath"
	"strings"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

type documentJobRequest struct {
	Action string          `json:"action"`
	Path   string          `json:"path,omitempty"`
	Source documentSource  `json:"source,omitempty"`
	Draft  json.RawMessage `json:"draft,omitempty"`
}

type documentInputs struct {
	Fields      []string                `json:"fields"`
	Slides      []ooxml.SlideTextFields `json:"slides,omitempty"`
	Charts      []documentChart         `json:"charts,omitempty"`
	Headers     []string                `json:"headers"`
	Choices     []reportWorkbookChoice  `json:"source_choices,omitempty"`
	SourceIssue string                  `json:"source_issue,omitempty"`
}

type documentChart struct {
	Name   string   `json:"name"`
	Series []string `json:"series"`
}

// RunDocumentPane uses the companion's bound document identity for saved-file
// operations started from the Word or PowerPoint task pane.
func RunDocumentPane(ctx context.Context, app ooxml.App, document string, payload json.RawMessage) (any, error) {
	if !filepath.IsAbs(document) {
		return nil, fmt.Errorf("save the current document as a local %s file first", app.Extension())
	}
	var request documentJobRequest
	if err := decodeSpec(payload, &request); err != nil {
		return nil, err
	}
	if request.Path != "" && !filepath.IsAbs(request.Path) {
		return nil, fmt.Errorf("choose a full local file or folder path")
	}
	if request.Action == "document-inspect" {
		return inspectDocument(ctx, app, document, request.Source)
	}
	directory := ""
	if request.Action == "document-open" {
		saved, err := readPaneJob(request.Path)
		if err != nil {
			return nil, err
		}
		request.Draft, directory = saved, filepath.Dir(request.Path)
	}
	var header struct{ Kind string }
	if err := json.Unmarshal(request.Draft, &header); err != nil {
		return nil, err
	}
	var spec any
	var run func(output string) (documentPreview, error)
	reader := &data.Reader{}
	switch header.Kind {
	case documentTemplateKind:
		var draft documentTemplate
		if err := decodeSpec(request.Draft, &draft); err != nil {
			return nil, err
		}
		if draft.App != app || draft.Version != 1 {
			return nil, fmt.Errorf("open a template job for %s", app)
		}
		draft.Template = document
		if err := resolvePaneSource(&draft.Source, directory); err != nil {
			return nil, err
		}
		spec = draft
		run = func(output string) (documentPreview, error) {
			return runDocumentTemplate(ctx, reader, draft, "", output)
		}
	case chartRefreshKind:
		var draft chartRefresh
		if err := decodeSpec(request.Draft, &draft); err != nil {
			return nil, err
		}
		if app != ooxml.SlidesApp || draft.Version != 1 {
			return nil, fmt.Errorf("open chart jobs in PowerPoint")
		}
		draft.Deck = document
		if err := resolvePaneSource(&draft.Source, directory); err != nil {
			return nil, err
		}
		spec = draft
		run = func(output string) (documentPreview, error) {
			return runChartRefresh(ctx, reader, draft, "", output)
		}
	case repeatSlideKind:
		var draft repeatSlide
		if err := decodeSpec(request.Draft, &draft); err != nil {
			return nil, err
		}
		if app != ooxml.SlidesApp || draft.Version != 1 {
			return nil, fmt.Errorf("open slide repeat jobs in PowerPoint")
		}
		draft.Deck = document
		if err := resolvePaneSource(&draft.Source, directory); err != nil {
			return nil, err
		}
		spec = draft
		run = func(output string) (documentPreview, error) {
			return runRepeatSlide(ctx, reader, draft, "", output)
		}
	default:
		return nil, fmt.Errorf("choose an OfficeRoutines document job")
	}
	switch request.Action {
	case "document-open":
		return spec, nil
	case "document-save":
		if _, err := run(""); err != nil {
			return nil, err
		}
		return nil, savePaneJob(ctx, request.Path, spec)
	case "document-preview":
		return run("")
	case "document-run":
		if request.Path == "" {
			return nil, fmt.Errorf("choose where to save the results")
		}
		return run(request.Path)
	}
	return nil, fmt.Errorf("unknown document job action")
}

func resolvePaneSource(source *documentSource, directory string) error {
	if source.File == "" {
		return fmt.Errorf("choose a saved source file")
	}
	source.File = relativeTo(directory, source.File)
	if !filepath.IsAbs(source.File) {
		return fmt.Errorf("choose a full local path for the source file")
	}
	return nil
}

func inspectDocument(ctx context.Context, app ooxml.App, path string, source documentSource) (documentInputs, error) {
	result := documentInputs{Fields: []string{}, Headers: []string{}}
	text, err := ooxml.OpenNamedText(ctx, path, app)
	if err != nil {
		return result, err
	}
	result.Fields = text.Fields()
	result.Slides = text.SlideFields()
	if err := text.Close(); err != nil {
		return result, err
	}
	if app == ooxml.SlidesApp {
		deck, err := ooxml.ReadPowerPoint(path)
		if err != nil {
			return result, err
		}
		for _, chart := range deck.Charts {
			if chart.Name == "" {
				continue
			}
			description := documentChart{Name: chart.Name}
			for _, series := range chart.Series {
				description.Series = append(description.Series, series.Name)
			}
			result.Charts = append(result.Charts, description)
		}
	}
	if source.File == "" {
		return result, nil
	}
	if !filepath.IsAbs(source.File) {
		return result, fmt.Errorf("choose a full local path for the source file")
	}
	switch strings.ToLower(filepath.Ext(source.File)) {
	case ".csv":
		headers, err := firstReportRow(ctx, source.File, "")
		if err != nil {
			return result, err
		}
		result.Headers = uniqueReportHeaders(headers)
	case ".xlsx":
		var inputs TableReportInputs
		err := inspectWorkbookInput(ctx, source.File, ReportWorkbookInput{Sheet: source.Sheet, Table: source.Table}, &inputs)
		if err != nil {
			return result, err
		}
		result.Headers, result.Choices, result.SourceIssue = inputs.Headers, inputs.SourceChoices, inputs.SourceIssue
	default:
		return result, fmt.Errorf("choose a CSV or XLSX source file")
	}
	return result, nil
}
