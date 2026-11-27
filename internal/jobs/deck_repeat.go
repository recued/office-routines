package jobs

import (
	"context"
	"fmt"
	"path/filepath"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

type repeatSlide struct {
	Version int               `json:"version"`
	Kind    string            `json:"kind"`
	Deck    string            `json:"deck"`
	SlideID uint32            `json:"slide_id"`
	Source  documentSource    `json:"source"`
	Fields  []documentMapping `json:"fields"`
	Output  string            `json:"output,omitempty"`
}

func runRepeatSlide(ctx context.Context, reader *data.Reader, spec repeatSlide, directory, output string) (result documentPreview, err error) {
	if spec.Version != 1 || spec.Kind != repeatSlideKind || spec.SlideID == 0 ||
		len(spec.Fields) == 0 || len(spec.Fields) > ooxml.MaxTextTargets {
		return result, fmt.Errorf("choose a PowerPoint slide and named text mappings")
	}
	source := relativeTo(directory, spec.Deck)
	if err := requireExtension(source, ".pptx"); err != nil {
		return result, err
	}
	selection, err := spec.Source.selection(directory)
	if err != nil {
		return result, err
	}
	headers, indexes, err := documentProjection(spec.Fields, "")
	if err != nil {
		return result, err
	}
	generate := func(snapshot, destination string) error {
		slide, err := ooxml.OpenRepeatedSlide(ctx, snapshot, spec.SlideID)
		if err != nil {
			return err
		}
		defer slide.Close()
		receipt, err := slide.Build(ctx, destination, func(emit func([]ooxml.TextEdit) error) error {
			return reader.ProjectSelection(ctx, selection, headers, func(row int, columns []string, format data.Format) error {
				if err := emit(documentEdits(spec.Fields, indexes, columns)); err != nil {
					return fmt.Errorf("source row %d: %w", row+format.RowOffset, err)
				}
				return nil
			})
		})
		result.Rows, result.Slides, result.Sample = receipt.Rows, receipt.Slides, receipt.Sample
		return err
	}
	if output == "" {
		err = generate(source, "")
		return result, err
	}
	if err := requireExtension(output, ".pptx"); err != nil {
		return result, err
	}
	result.File = filepath.Base(output)
	err = publishStaged(ctx, output, "deck.pptx", func(stage string) error {
		snapshot := filepath.Join(stage, "template.pptx")
		if err := data.CopySaved(ctx, source, snapshot); err != nil {
			return err
		}
		return generate(snapshot, filepath.Join(stage, "deck.pptx"))
	})
	return result, err
}
