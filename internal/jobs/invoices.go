package jobs

import (
	"context"
	"crypto/sha256"
	"fmt"
	"math"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"time"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/ooxml"
)

type InvoiceJob struct {
	Version  int    `json:"version"`
	Kind     string `json:"kind"`
	Invoices struct {
		InputTable
		ID       string `json:"id_column"`
		Customer string `json:"customer_column"`
		Date     string `json:"date_column"`
	} `json:"invoices"`
	Items struct {
		InputTable
		ID          string `json:"id_column"`
		Description string `json:"description_column"`
		Quantity    string `json:"quantity_column"`
		UnitCents   string `json:"unit_cents_column"`
	} `json:"items"`
	Template struct {
		File      string `json:"file"`
		LineTable string `json:"line_table_caption"`
		Columns   struct {
			Description string `json:"description"`
			Quantity    string `json:"quantity"`
			UnitPrice   string `json:"unit_price"`
			Amount      string `json:"amount"`
		} `json:"line_columns"`
	} `json:"template"`
	Output string `json:"output"`
}

type invoice struct {
	ID, Customer, Date string
	Name               string
	Cents              int64
	Lines              []invoiceLine
}

type invoiceLine struct {
	Description string
	Quantity    int64
	UnitCents   int64
	Amount      int64
}

func generateInvoices(ctx context.Context, reader *data.Reader, client *officecli.Client, directory, output string, spec InvoiceJob) (int, error) {
	input := relativeTo(directory, spec.Template.File)
	if err := requireExtension(input, ".docx"); err != nil {
		return 0, err
	}
	if strings.TrimSpace(spec.Template.LineTable) == "" {
		return 0, fmt.Errorf("the invoice template requires a line table caption")
	}
	invoices, err := readInvoices(ctx, reader, directory, spec)
	if err != nil {
		return 0, err
	}
	err = writeBundle(ctx, output, func(stage string) error {
		// The same private template bytes back each merge and its readback check.
		private, err := os.MkdirTemp(stage, ".template-")
		if err != nil {
			return err
		}
		template := filepath.Join(private, "template.docx")
		if err := data.CopySaved(ctx, input, template); err != nil {
			return err
		}
		snapshot, err := ooxml.ReadWord(template)
		if err != nil {
			return err
		}
		tableIndex, table, err := snapshot.Body.Table(spec.Template.LineTable)
		if err != nil {
			return err
		}
		if len(table.Rows) != 1 {
			return fmt.Errorf("invoice line table %q requires a single header row", spec.Template.LineTable)
		}
		cols := spec.Template.Columns
		positions, err := wordColumns(table, cols.Description, cols.Quantity, cols.UnitPrice, cols.Amount)
		if err != nil {
			return err
		}
		texts := snapshot.Texts()
		for _, key := range []string{"invoice_id", "customer", "date", "total"} {
			if !slices.ContainsFunc(texts, func(text string) bool {
				return strings.Contains(text, "{{"+key+"}}")
			}) {
				return fmt.Errorf("invoice template is missing field {{%s}}", key)
			}
		}
		width := len(table.Rows[0].Cells)
		register := [][]any{{"Invoice ID", "Customer", "Total cents"}}
		for _, item := range invoices {
			if err := writeInvoice(ctx, client, template, filepath.Join(stage, item.Name), snapshot, item, tableIndex, width, positions); err != nil {
				return fmt.Errorf("invoice %q: %w", item.ID, err)
			}
			register = append(register, []any{item.ID, item.Customer, item.Cents})
		}
		if err := os.RemoveAll(private); err != nil {
			return err
		}
		return writeWorkbook(ctx, client, filepath.Join(stage, "register.xlsx"), register)
	})
	return len(invoices), err
}

func writeInvoice(ctx context.Context, client *officecli.Client, template, output string, snapshot ooxml.Word, item *invoice, table, width int, positions []int) error {
	fields := map[string]string{
		"invoice_id": item.ID, "customer": item.Customer, "date": item.Date, "total": money(item.Cents),
	}
	if err := client.Merge(ctx, template, output, fields); err != nil {
		return err
	}
	var expected [][]string
	edits := make([]officecli.Edit, 0, len(item.Lines))
	for _, line := range item.Lines {
		data := []string{line.Description, strconv.FormatInt(line.Quantity, 10), money(line.UnitCents), money(line.Amount)}
		row := make([]string, width)
		for i, col := range positions {
			row[col] = data[i]
		}
		props := make(map[string]any, width)
		for i, value := range row {
			props[fmt.Sprintf("c%d", i+1)] = value
		}
		edits = append(edits, officecli.Edit{
			Command: "add", Path: fmt.Sprintf("/body/tbl[%d]", table), Type: "row", Props: props,
		})
		expected = append(expected, row)
	}
	if len(edits) > 0 {
		if err := client.Batch(ctx, output, edits); err != nil {
			return err
		}
	}
	actual, err := ooxml.ReadWord(output)
	if err != nil {
		return err
	}
	replacements := make([]string, 0, 2*len(fields))
	for key, value := range fields {
		replacements = append(replacements, "{{"+key+"}}", value)
	}
	return ooxml.CheckWord(snapshot, actual, strings.NewReplacer(replacements...), table, expected)
}

func readInvoices(ctx context.Context, reader *data.Reader, directory string, spec InvoiceJob) ([]*invoice, error) {
	headers := spec.Invoices
	lines := spec.Items
	records := make(map[string]*invoice)
	names := make(map[string]string)
	countInvoices := 0
	get := func(id string) *invoice {
		record := records[id]
		if record == nil {
			id = strings.Clone(id)
			record = &invoice{ID: id}
			records[id] = record
		}
		return record
	}
	err := reader.ProjectAll(ctx, []data.Projection{{
		Selection: data.Selection{Path: relativeTo(directory, headers.File), Sheet: headers.Sheet},
		Columns:   []string{headers.ID, headers.Customer, headers.Date},
		Visit: func(_ int, fields []string, _ data.Format) error {
			id, customer, date := fields[0], fields[1], fields[2]
			if strings.TrimSpace(id) == "" || strings.TrimSpace(customer) == "" {
				return fmt.Errorf("invoice ID and customer are required")
			}
			record := get(id)
			if record.Name != "" {
				return fmt.Errorf("duplicate invoice ID %q", id)
			}
			if _, err := time.Parse(time.DateOnly, date); err != nil {
				return fmt.Errorf("issued date for %q must use YYYY-MM-DD", id)
			}
			name := invoiceFile(id)
			folded := strings.ToLower(name)
			if other, exists := names[folded]; exists {
				return fmt.Errorf("invoice IDs %q and %q resolve to the same output filename", other, id)
			}
			names[folded] = record.ID
			record.Customer, record.Date, record.Name = strings.Clone(customer), strings.Clone(date), name
			countInvoices++
			return nil
		},
	}, {
		Selection: data.Selection{Path: relativeTo(directory, lines.File), Sheet: lines.Sheet},
		Columns:   []string{lines.ID, lines.Description, lines.Quantity, lines.UnitCents},
		Visit: func(_ int, fields []string, _ data.Format) error {
			record := get(fields[0])
			count, err := data.NonnegativeInteger(fields[2], lines.Quantity)
			if err != nil {
				return err
			}
			cents, err := data.NonnegativeInteger(fields[3], lines.UnitCents)
			if err != nil {
				return err
			}
			if count != 0 && cents > math.MaxInt64/count {
				return fmt.Errorf("line item amount overflow for invoice %q", record.ID)
			}
			amount := count * cents
			if amount > maxExcelInteger-record.Cents {
				return fmt.Errorf("total for invoice %q exceeds the exact worksheet integer range", record.ID)
			}
			record.Cents += amount
			record.Lines = append(record.Lines, invoiceLine{
				Description: strings.Clone(fields[1]), Quantity: count, UnitCents: cents, Amount: amount,
			})
			return nil
		},
	}})
	if err != nil {
		return nil, err
	}
	if countInvoices == 0 {
		return nil, fmt.Errorf("invoice source has a header and no records")
	}
	result := make([]*invoice, 0, len(records))
	for _, record := range records {
		if record.Name == "" {
			return nil, fmt.Errorf("line item for unknown invoice %q", record.ID)
		}
		result = append(result, record)
	}
	slices.SortFunc(result, func(a, b *invoice) int { return strings.Compare(a.ID, b.ID) })
	return result, nil
}

func invoiceFile(id string) string {
	return portableOfficeFilename(id, "invoice", ".docx")
}

func portableOfficeFilename(id, prefix, extension string) string {
	safe := len(id) <= 100
	for _, letter := range id {
		safe = safe && (letter >= '0' && letter <= '9' ||
			letter >= 'A' && letter <= 'Z' || letter >= 'a' && letter <= 'z' ||
			letter == '-' || letter == '_')
	}
	stem := strings.ToUpper(id)
	switch stem {
	case "CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5",
		"COM6", "COM7", "COM8", "COM9", "LPT1", "LPT2", "LPT3", "LPT4",
		"LPT5", "LPT6", "LPT7", "LPT8", "LPT9":
		safe = false
	}
	if safe {
		return id + extension
	}
	digest := sha256.Sum256([]byte(id))
	return fmt.Sprintf("%s-%x%s", prefix, digest[:16], extension)
}

func money(cents int64) string {
	return fmt.Sprintf("%d.%02d", cents/100, cents%100)
}
