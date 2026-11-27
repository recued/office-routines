package jobs

import (
	"context"
	"fmt"
	"math"
	"path/filepath"
	"reflect"
	"strconv"
	"strings"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/ooxml"
)

type ReportJob struct {
	Version int    `json:"version"`
	Kind    string `json:"kind"`
	Regions struct {
		InputTable
		Region   string `json:"region_column"`
		Quantity string `json:"quantity_column"`
	} `json:"regions"`
	Word struct {
		File     string `json:"file"`
		Bookmark string `json:"total_bookmark"`
		Table    string `json:"table_caption"`
		Region   string `json:"region_header"`
		Quantity string `json:"quantity_header"`
	} `json:"word"`
	PowerPoint struct {
		File   string `json:"file"`
		Chart  string `json:"chart_name"`
		Series string `json:"series_name"`
	} `json:"powerpoint"`
	Output string `json:"output"`
}

func refreshReport(ctx context.Context, reader *data.Reader, client *officecli.Client, directory, output string, spec ReportJob) (int, error) {
	word, deck := relativeTo(directory, spec.Word.File), relativeTo(directory, spec.PowerPoint.File)
	if err := requireExtension(word, ".docx"); err != nil {
		return 0, err
	}
	if err := requireExtension(deck, ".pptx"); err != nil {
		return 0, err
	}
	if spec.Word.Bookmark == "" || spec.Word.Table == "" || spec.PowerPoint.Chart == "" ||
		spec.PowerPoint.Series == "" {
		return 0, fmt.Errorf("report requires a Word bookmark and table caption, and a PowerPoint chart and series name")
	}
	totals, overall, err := reportData(ctx, reader, directory, spec)
	if err != nil {
		return 0, err
	}
	err = writeBundle(ctx, output, func(stage string) error {
		note := filepath.Join(stage, filepath.Base(word))
		presentation := filepath.Join(stage, filepath.Base(deck))
		if err := data.CopySaved(ctx, word, note); err != nil {
			return err
		}
		if err := data.CopySaved(ctx, deck, presentation); err != nil {
			return err
		}
		if err := refreshWord(ctx, client, spec, note, totals, overall); err != nil {
			return fmt.Errorf("refresh Word report: %w", err)
		}
		if err := refreshDeck(ctx, client, spec, presentation, totals); err != nil {
			return fmt.Errorf("refresh PowerPoint report: %w", err)
		}
		return nil
	})
	return len(totals), err
}

func reportData(ctx context.Context, reader *data.Reader, directory string, spec ReportJob) (map[string]int64, int64, error) {
	source := spec.Regions
	selection := data.Selection{Path: relativeTo(directory, source.File), Sheet: source.Sheet}
	return categoryTotals(ctx, reader, selection, source.Region, source.Quantity)
}

func categoryTotals(ctx context.Context, reader *data.Reader, source data.Selection, category, value string) (map[string]int64, int64, error) {
	totals := make(map[string]int64)
	var overall int64
	err := reader.ProjectSelection(ctx, source, []string{category, value}, func(_ int, fields []string, _ data.Format) error {
		name := fields[0]
		if strings.TrimSpace(name) == "" {
			return fmt.Errorf("region name is required")
		}
		if _, exists := totals[name]; exists {
			return fmt.Errorf("duplicate report region %q", name)
		}
		count, err := data.NonnegativeInteger(fields[1], value)
		if err != nil {
			return err
		}
		if count > maxExcelInteger {
			return fmt.Errorf("region %q quantity exceeds the exact chart integer range", name)
		}
		if overall > math.MaxInt64-count {
			return fmt.Errorf("report total overflow")
		}
		totals[name] = count
		overall += count
		return nil
	})
	if err != nil {
		return nil, 0, err
	}
	if len(totals) == 0 {
		return nil, 0, fmt.Errorf("report source has a header and no records")
	}
	return totals, overall, nil
}

func refreshWord(ctx context.Context, client *officecli.Client, spec ReportJob, path string, totals map[string]int64, overall int64) error {
	expected, err := ooxml.ReadWord(path)
	if err != nil {
		return err
	}
	paragraph, start, end, err := expected.Body.Bookmark(spec.Word.Bookmark)
	if err != nil {
		return err
	}
	total := strconv.FormatInt(overall, 10)
	paragraph.Text = paragraph.Text[:start] + total + paragraph.Text[end:]
	edits := []officecli.Edit{{
		Command: "set", Path: "/bookmark[@name=" + spec.Word.Bookmark + "]",
		Props: map[string]any{"text": total},
	}}
	index, table, err := expected.Body.Table(spec.Word.Table)
	if err != nil {
		return err
	}
	columns, err := wordColumns(table, spec.Word.Region, spec.Word.Quantity)
	if err != nil {
		return err
	}
	seen := make(map[string]bool)
	for i, row := range table.Rows[1:] {
		if len(row.Cells) != len(table.Rows[0].Cells) {
			return fmt.Errorf("Word report row %d differs from its table header width", i+2)
		}
		key := row.Cells[columns[0]].Text()
		count, exists := totals[key]
		if !exists || seen[key] {
			return fmt.Errorf("Word report region %q occurs twice or has no corresponding source row", key)
		}
		seen[key] = true
		cell := &row.Cells[columns[1]]
		if len(cell.Paragraphs) != 1 || &cell.Paragraphs[0] == paragraph {
			return fmt.Errorf("Word report value cell for %q requires its own paragraph", key)
		}
		text := strconv.FormatInt(count, 10)
		cell.Paragraphs[0].Text = text
		edits = append(edits, officecli.Edit{
			Command: "set", Path: fmt.Sprintf("/body/tbl[%d]/tr[%d]/tc[%d]", index, i+2, columns[1]+1),
			Props: map[string]any{"text": text},
		})
	}
	if len(seen) != len(totals) {
		return fmt.Errorf("Word table region keys must match the report source")
	}
	if err := client.Batch(ctx, path, edits); err != nil {
		return err
	}
	actual, err := ooxml.ReadWord(path)
	if err != nil {
		return err
	}
	if err := ooxml.CheckWord(expected, actual, nil, 0, nil); err != nil {
		return err
	}
	saved, start, end, err := actual.Body.Bookmark(spec.Word.Bookmark)
	if err != nil {
		return err
	}
	if saved.Text[start:end] != total {
		return fmt.Errorf("saved Word bookmark differs from the prepared total")
	}
	return nil
}

func refreshDeck(ctx context.Context, client *officecli.Client, spec ReportJob, path string, totals map[string]int64) error {
	plan, err := prepareChart(path, spec.PowerPoint.Chart, spec.PowerPoint.Series, totals)
	if err != nil {
		return err
	}
	return plan.write(ctx, client, path)
}

type chartPlan struct {
	expected ooxml.PowerPoint
	edit     officecli.Edit
	sample   []ooxml.TextChange
	chart    *ooxml.Chart
	index    int
}

func prepareChart(path, chartName, seriesName string, totals map[string]int64) (chartPlan, error) {
	var plan chartPlan
	expected, err := ooxml.ReadPowerPoint(path)
	if err != nil {
		return plan, err
	}
	chart, err := expected.Chart(chartName)
	if err != nil {
		return plan, err
	}
	index, series, err := chart.NamedSeries(seriesName)
	if err != nil {
		return plan, err
	}
	if len(series.Categories) != len(totals) || len(series.Values) != len(series.Categories) {
		return plan, fmt.Errorf("PowerPoint chart categories must match the report source")
	}
	seen := make(map[string]bool)
	for i, key := range series.Categories {
		count, exists := totals[key]
		if !exists || seen[key] {
			return plan, fmt.Errorf("PowerPoint category %q occurs twice or has no corresponding source row", key)
		}
		seen[key] = true
		value := strconv.FormatInt(count, 10)
		if len(plan.sample) < 25 {
			plan.sample = append(plan.sample, ooxml.TextChange{Target: key, Before: series.Values[i], After: value})
		}
		series.Values[i] = value
	}
	plan.expected = expected
	plan.chart, plan.index = chart, index
	plan.edit = officecli.Edit{
		Command: "set", Path: fmt.Sprintf("/slide[%d]/chart[@id=%d]", chart.Slide, chart.ID),
		Props: map[string]any{fmt.Sprintf("series%d.values", index): strings.Join(series.Values, ",")},
	}
	return plan, nil
}

func (plan chartPlan) write(ctx context.Context, client *officecli.Client, path string) error {
	if err := client.Batch(ctx, path, []officecli.Edit{plan.edit}); err != nil {
		return err
	}
	return plan.verify(path)
}

func (plan chartPlan) verify(path string) error {
	actual, err := ooxml.ReadPowerPoint(path)
	if err != nil {
		return err
	}
	if !reflect.DeepEqual(actual, plan.expected) {
		return fmt.Errorf("saved slide text, chart identities, or series differ from the prepared report")
	}
	return nil
}
