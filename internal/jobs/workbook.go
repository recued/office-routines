package jobs

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"github.com/xuri/excelize/v2"

	"officerelay/internal/data"
	"officerelay/internal/officecli"
)

func writeWorkbook(ctx context.Context, client *officecli.Client, destination string, rows [][]any) error {
	if !strings.EqualFold(filepath.Ext(destination), ".xlsx") {
		return fmt.Errorf("output path must end in .xlsx")
	}
	destination, err := filepath.Abs(destination)
	if err != nil {
		return err
	}
	if len(rows) > 1_048_576 {
		return fmt.Errorf("result contains more rows than one Excel worksheet")
	}
	dir, err := os.MkdirTemp(filepath.Dir(destination), ".officerelay-")
	if err != nil {
		return err
	}
	defer os.RemoveAll(dir)
	staged := filepath.Join(dir, "result.xlsx")
	if err := client.Create(ctx, staged); err != nil {
		return err
	}
	edits := make([]officecli.Edit, 0, len(rows)*len(rows[0]))
	for row, values := range rows {
		for col, value := range values {
			address, err := excelize.CoordinatesToCellName(col+1, row+1)
			if err != nil {
				return err
			}
			edits = append(edits, officecli.Edit{
				Command: "set", Path: "/Sheet1/" + address, Props: map[string]any{"value": value},
			})
		}
	}
	if err := client.Batch(ctx, staged, edits); err != nil {
		return err
	}
	if err := checkWorkbook(ctx, staged, rows); err != nil {
		return fmt.Errorf("check saved workbook: %w", err)
	}
	// Create the final entry from the verified file on the same filesystem.
	// Link fails if another job has already created the destination.
	if err := os.Link(staged, destination); err != nil {
		return fmt.Errorf("publish workbook to %s: %w", destination, err)
	}
	return nil
}

func checkWorkbook(ctx context.Context, path string, expected [][]any) error {
	read := 0
	err := data.Rows(ctx, path, "Sheet1", func(number int, values []string) error {
		if number > len(expected) {
			return fmt.Errorf("unexpected extra row")
		}
		wanted := expected[number-1]
		if len(values) != len(wanted) {
			return fmt.Errorf("got %d cells, expected %d", len(values), len(wanted))
		}
		for column, value := range wanted {
			if values[column] != fmt.Sprint(value) {
				return fmt.Errorf("cell %d differs from the prepared value", column+1)
			}
		}
		read++
		return nil
	})
	if err != nil {
		return err
	}
	if read != len(expected) {
		return fmt.Errorf("got %d rows, expected %d", read, len(expected))
	}
	return nil
}
