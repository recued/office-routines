package jobs

import (
	"context"
	"fmt"
	"os"
	"path/filepath"

	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
)

type chartRefresh struct {
	Version  int            `json:"version"`
	Kind     string         `json:"kind"`
	Deck     string         `json:"deck"`
	Chart    string         `json:"chart"`
	Series   string         `json:"series"`
	Source   documentSource `json:"source"`
	Category string         `json:"category_column"`
	Value    string         `json:"value_column"`
	Output   string         `json:"output,omitempty"`
}

func runChartRefresh(ctx context.Context, reader *data.Reader, spec chartRefresh, directory, output string) (documentPreview, error) {
	var result documentPreview
	if spec.Version != 1 || spec.Kind != chartRefreshKind || spec.Chart == "" || spec.Series == "" ||
		spec.Category == "" || spec.Value == "" || spec.Category == spec.Value {
		return result, fmt.Errorf("choose one chart series and separate category and whole-number value columns")
	}
	path := relativeTo(directory, spec.Deck)
	if err := requireExtension(path, ".pptx"); err != nil {
		return result, err
	}
	selection, err := spec.Source.selection(directory)
	if err != nil {
		return result, err
	}
	totals, _, err := categoryTotals(ctx, reader, selection, spec.Category, spec.Value)
	if err != nil {
		return result, err
	}
	result.Rows, result.File = len(totals), filepath.Base(path)
	if output == "" {
		plan, err := prepareChart(path, spec.Chart, spec.Series, totals)
		result.Sample = plan.sample
		if err != nil {
			return result, err
		}
		return result, ooxml.UpdateChartSeries(ctx, path, "", *plan.chart, plan.index)
	}
	err = writeBundle(ctx, output, func(stage string) error {
		input, err := os.MkdirTemp(stage, ".deck-")
		if err != nil {
			return err
		}
		snapshot := filepath.Join(input, result.File)
		if err := data.CopySaved(ctx, path, snapshot); err != nil {
			return err
		}
		plan, err := prepareChart(snapshot, spec.Chart, spec.Series, totals)
		if err != nil {
			return err
		}
		result.Sample = plan.sample
		copyPath := filepath.Join(stage, result.File)
		if err := ooxml.UpdateChartSeries(ctx, snapshot, copyPath, *plan.chart, plan.index); err != nil {
			return err
		}
		if err := plan.verify(copyPath); err != nil {
			return err
		}
		return os.RemoveAll(input)
	})
	return result, err
}
