package jobs

import (
	"bytes"
	"context"
	"encoding/json"
	"os"
	"path/filepath"
	"slices"
	"testing"

	"github.com/xuri/excelize/v2"
)

func TestCompareAmountsKeepsRepeatedCandidatesAndReplacesReviewMarks(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	source := filepath.Join(root, "Combined.xlsx")
	book := excelize.NewFile()
	for index, cells := range [][]any{
		{"Bank", "Book", "Formula"}, {100, 68}, {42, "100.00"}, {100, 7}, {7, 25}, {-25, ""}, {20, 20}, {20, 20},
	} {
		start, _ := excelize.CoordinatesToCellName(1, index+1)
		if err := book.SetSheetRow("Sheet1", start, &cells); err != nil {
			t.Fatal(err)
		}
	}
	if err := book.SetCellFormula("Sheet1", "C2", "=SUM(A2:B2)"); err != nil {
		t.Fatal(err)
	}
	originalStyle, err := book.NewConditionalStyle(&excelize.Style{Font: &excelize.Font{Bold: true}})
	if err != nil {
		t.Fatal(err)
	}
	if err := book.SetConditionalFormat("Sheet1", "A2:A8", []excelize.ConditionalFormatOptions{{
		Type: "formula", Criteria: "A2>0", Format: &originalStyle, StopIfTrue: true,
	}}); err != nil {
		t.Fatal(err)
	}
	if err := book.SaveAs(source); err != nil {
		t.Fatal(err)
	}
	_ = book.Close()

	job := AmountJob{
		Version: 1, Kind: amountJobKind,
		Left:  AmountSource{Path: source, Sheet: "Sheet1", Column: "A", FirstRow: 2},
		Right: AmountSource{Path: source, Sheet: "Sheet1", Column: "B", FirstRow: 2},
	}
	before := readReportFixture(t, source)
	review, err := compareAmounts(ctx, job, root, nil)
	if err != nil || review.Differences != 5 ||
		!slices.Equal(review.LeftRows, []int{2, 3, 4, 6}) || !slices.Equal(review.RightRows, []int{2, 3, 5}) ||
		review.Groups[len(review.Groups)-1] != (AmountGroup{Amount: "100.00", Left: 2, Right: 1}) {
		t.Fatalf("wrong review: %+v, %v", review, err)
	}
	first := filepath.Join(root, "first")
	if receipt, err := runAmountJob(ctx, job, root, first, review.Digest); err != nil || receipt.Rows != 7 {
		t.Fatalf("wrong copy receipt: %+v, %v", receipt, err)
	}
	copyPath := filepath.Join(first, filepath.Base(source))
	assertAmountRules(t, copyPath, "A2:A4 A6 B2:B3 B5")
	if !bytes.Equal(before, readReportFixture(t, source)) {
		t.Fatal("created review copies changed the source workbook")
	}

	changed, err := excelize.OpenFile(copyPath)
	if err != nil {
		t.Fatal(err)
	}
	if err := changed.SetCellValue("Sheet1", "B4", 42); err != nil {
		t.Fatal(err)
	}
	if err := changed.Save(); err != nil {
		t.Fatal(err)
	}
	_ = changed.Close()
	job.Left.Path, job.Right.Path = copyPath, copyPath
	second := filepath.Join(root, "second")
	if _, err := runAmountJob(ctx, job, root, second, review.Digest); err == nil {
		t.Fatal("a changed amount passed an earlier preview")
	}
	if _, err := os.Stat(second); !os.IsNotExist(err) {
		t.Fatalf("an outdated comparison left a result: %v", err)
	}
	if _, err := runAmountJob(ctx, job, root, second, ""); err != nil {
		t.Fatal(err)
	}
	assertAmountRules(t, filepath.Join(second, filepath.Base(source)), "A2 A4:A6 B2:B3 B5")
}

func assertAmountRules(t *testing.T, path, ranges string) {
	t.Helper()
	book, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatal(err)
	}
	defer book.Close()
	rules, err := book.GetConditionalFormats("Sheet1")
	if err != nil || len(rules) != 2 || len(rules["A2:A8"]) != 1 || !rules["A2:A8"][0].StopIfTrue ||
		len(rules[ranges]) != 1 || rules[ranges][0].Criteria != `N("OfficeRoutines amount review v1")=0` {
		t.Fatalf("%s has unexpected conditional formats: %+v, %v", path, rules, err)
	}
	if formula, err := book.GetCellFormula("Sheet1", "C2"); err != nil || formula != "=SUM(A2:B2)" {
		t.Fatalf("the review changed an existing formula: %q, %v", formula, err)
	}
}

func workspaceRequest(t *testing.T, ctx context.Context, workbook string, request any) (any, error) {
	t.Helper()
	payload, err := json.Marshal(request)
	if err != nil {
		t.Fatal(err)
	}
	return RunWorkbookPane(ctx, workbook, payload)
}

func TestWorkbookPaneSavesJobsThatCanRunWithExcelClosed(t *testing.T) {
	ctx := t.Context()
	root := t.TempDir()
	master := filepath.Join(root, "master.xlsx")
	makeFillTemplate(t, master, false)
	inputs := filepath.Join(root, "source.xlsx")
	makeReportSource(t, inputs, "Source", "Incoming", []string{"0001", "0002"}, false)
	jobPath := filepath.Join(root, "report-job.json")
	draft := tableReportSpec{Version: 1, Kind: tableReportKind, Mode: "fill",
		Base: filepath.Join(root, "wrong.xlsx"), Inputs: inputs, Table: "Stock", WorkbookInput: &ReportWorkbookInput{Table: "Incoming"},
		Values: []reportMapping{{Source: "item", Target: "SKU", Type: "text"}, {Source: "units", Target: "Units", Type: "integer"}},
	}
	if _, err := workspaceRequest(t, ctx, master, map[string]any{"action": "report-save", "path": jobPath, "draft": draft}); err != nil {
		t.Fatal(err)
	}
	report, err := Run(ctx, Options{JobPath: jobPath, OutputPath: filepath.Join(root, "filled.xlsx")}, nil, "")
	if err != nil || report.Rows != 2 {
		t.Fatalf("pane's report does not work as a file job: %+v, %v", report, err)
	}
	spec := AmountJob{Version: 1, Kind: amountJobKind,
		Left:  AmountSource{Sheet: "Source", Column: "E", FirstRow: 5, LastRow: 6},
		Right: AmountSource{Path: inputs, Sheet: "Summary", Column: "B", FirstRow: 2},
	}
	reply, err := workspaceRequest(t, ctx, inputs, map[string]any{
		"action": "amount-preview", "draft": spec, "live": [2][]AmountCell{{{Row: 5, Value: "5"}, {Row: 6, Value: "6"}}, nil},
	})
	review, ok := reply.(AmountReview)
	if err != nil || !ok || review.Differences != 3 {
		t.Fatalf("mixed live/saved comparison: %+v, %v", reply, err)
	}
	comparePath := filepath.Join(root, "amount-job.json")
	if _, err := workspaceRequest(t, ctx, inputs, map[string]any{"action": "amount-save", "path": comparePath, "draft": spec}); err != nil {
		t.Fatal(err)
	}
	saved, err := PreviewAmountJob(ctx, comparePath, "")
	if err != nil || saved.Digest != review.Digest {
		t.Fatalf("pane and file input previews differ: %+v, %v", saved, err)
	}
}
