package jobs

import (
	"context"
	"encoding/csv"
	"fmt"
	"os"
	"path/filepath"
	"strconv"
	"strings"

	"officeroutines/internal/ooxml"
)

func exportAmountReview(ctx context.Context, spec AmountJob, review AmountReview, workbook, path string) error {
	if err := requireExtension(path, ".csv"); err != nil {
		return err
	}
	return publishStaged(ctx, path, "review.csv", func(stage string) error {
		file, err := os.OpenFile(filepath.Join(stage, "review.csv"), os.O_WRONLY|os.O_CREATE|os.O_EXCL, 0o600)
		if err != nil {
			return err
		}
		defer file.Close()
		writer := csv.NewWriter(file)
		if err := writer.Write([]string{"Amount", "First count", "Second count", "List", "Workbook", "Worksheet", "Cell"}); err != nil {
			return err
		}
		for _, group := range review.details {
			for i, source := range [2]AmountSource{spec.Left, spec.Right} {
				name := source.Path
				if name == "" {
					name = workbook
				}
				if !filepath.IsAbs(name) {
					name = "This workbook"
				} else {
					name = filepath.Base(name)
				}
				for _, row := range group.rows[i] {
					if err := ctx.Err(); err != nil {
						return err
					}
					if err := writer.Write([]string{group.Amount, strconv.Itoa(group.Left), strconv.Itoa(group.Right),
						[]string{"First", "Second"}[i], csvName(name), csvName(source.Sheet),
						strings.ToUpper(source.Column) + strconv.Itoa(row)}); err != nil {
						return err
					}
				}
			}
		}
		writer.Flush()
		if err := writer.Error(); err != nil {
			return err
		}
		return file.Sync()
	})
}

func csvName(name string) string {
	if trimmed := strings.TrimSpace(name); trimmed != "" && strings.ContainsRune("=+-@", rune(trimmed[0])) {
		return "'" + name
	}
	return name
}

func CopyAmountJob(ctx context.Context, path, output, expected string) (Receipt, error) {
	payload, err := readJob(ctx, path)
	if err != nil {
		return Receipt{}, err
	}
	var spec AmountJob
	if err := decodeSpec(payload, &spec); err != nil {
		return Receipt{}, err
	}
	return runAmountJob(ctx, spec, filepath.Dir(path), output, expected)
}

// Each review marks only the amount cells from its selected column.
func amountRanges(column string, rows []int) []string {
	var ranges []string
	for i := 0; i < len(rows); {
		first, last := rows[i], rows[i]
		i++
		for i < len(rows) && rows[i] == last+1 {
			last = rows[i]
			i++
		}
		address := column + strconv.Itoa(first)
		if first != last {
			address += ":" + column + strconv.Itoa(last)
		}
		ranges = append(ranges, address)
	}
	return ranges
}

func runAmountJob(ctx context.Context, spec AmountJob, directory, output, expected string) (Receipt, error) {
	if output == "" {
		return Receipt{}, fmt.Errorf("choose a new folder for the highlighted workbook copies")
	}
	sources, _, err := amountSources(spec, directory)
	if err != nil {
		return Receipt{}, err
	}
	review, err := compareAmounts(ctx, spec, directory, nil)
	if err != nil {
		return Receipt{}, err
	}
	if expected != "" && review.Digest != expected {
		return Receipt{}, fmt.Errorf("the saved amounts changed since preview; save the workbooks and preview again")
	}
	inputNames := [2]string{filepath.Base(sources[0].Path), filepath.Base(sources[1].Path)}
	if sources[0].Path != sources[1].Path && strings.EqualFold(inputNames[0], inputNames[1]) {
		inputNames[0] = "First - " + inputNames[0]
		inputNames[1] = "Second - " + inputNames[1]
	}
	rows := [2][]int{review.LeftRows, review.RightRows}

	err = writeBundle(ctx, output, func(stage string) error {
		for i, source := range sources {
			if i == 1 && source.Path == sources[0].Path {
				continue
			}
			destination := filepath.Join(stage, inputNames[i])
			marks := make(map[string][]string)
			err := withReportWorkbook(ctx, source.Path, func(book *ooxml.Workbook) error {
				for j, selection := range sources {
					if selection.Path != source.Path {
						continue
					}
					sheet, err := book.Sheet(selection.Sheet)
					if err != nil {
						return err
					}
					marks[sheet] = append(marks[sheet], amountRanges(selection.Column, rows[j])...)
				}
				return book.WriteReviewCopy(ctx, destination, marks)
			})
			if err != nil {
				return err
			}
			if err := withReportWorkbook(ctx, destination, func(book *ooxml.Workbook) error {
				return book.VerifyReviewMarks(ctx, marks)
			}); err != nil {
				return err
			}
		}
		copySpec := spec
		copySpec.Left.Path = filepath.Join(stage, inputNames[0])
		copySpec.Right.Path = filepath.Join(stage, inputNames[1])
		saved, err := compareAmounts(ctx, copySpec, stage, nil)
		if err != nil {
			return err
		}
		if saved.Digest != review.Digest {
			return fmt.Errorf("the workbook amounts changed while creating the review copies")
		}
		return nil
	})
	if err != nil {
		return Receipt{}, err
	}
	return Receipt{Output: output, Rows: len(review.LeftRows) + len(review.RightRows)}, nil
}
