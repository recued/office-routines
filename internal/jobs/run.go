package jobs

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"officerelay/internal/officecli"
	"officerelay/internal/pipeline"
	"officerelay/internal/publish"
)

type InputTable struct {
	File  string `json:"file"`
	Sheet string `json:"sheet,omitempty"`
}

type Receipt struct {
	Output         string           `json:"output"`
	Rows           int              `json:"rows"`
	OfficeCLICalls int              `json:"officecli_calls"`
	Pipeline       *pipeline.Result `json:"pipeline,omitempty"`
}

func Run(ctx context.Context, jobPath, inputDirectory, outputPath string, client *officecli.Client) (Receipt, error) {
	var receipt Receipt
	payload, err := os.ReadFile(jobPath)
	if err != nil {
		return receipt, err
	}
	var header struct {
		Version int    `json:"version"`
		Kind    string `json:"kind"`
		Output  string `json:"output"`
	}
	if err := json.Unmarshal(payload, &header); err != nil {
		return receipt, fmt.Errorf("decode job: %w", err)
	}
	if header.Version != 1 {
		return receipt, fmt.Errorf("unsupported job version %d", header.Version)
	}
	if inputDirectory == "" {
		inputDirectory = filepath.Dir(jobPath)
	}
	if outputPath == "" {
		if header.Output == "" {
			return receipt, fmt.Errorf("job requires an output path")
		}
		outputPath = relativeTo(filepath.Dir(jobPath), header.Output)
	}
	callsBefore := client.Calls
	var count int
	var pipelineResult *pipeline.Result
	switch header.Kind {
	case "compare_shipments":
		var spec Comparison
		if err := decodeSpec(payload, &spec); err != nil {
			return receipt, err
		}
		if len(spec.Shipments) == 0 {
			return receipt, fmt.Errorf("job requires at least one shipment source")
		}
		rows, err := compare(ctx, inputDirectory, spec)
		if err != nil {
			return receipt, err
		}
		if err := writeWorkbook(ctx, client, outputPath, rows); err != nil {
			return receipt, err
		}
		count = len(rows) - 1
	case "generate_invoices":
		var spec InvoiceJob
		if err := decodeSpec(payload, &spec); err != nil {
			return receipt, err
		}
		count, err = generateInvoices(ctx, client, inputDirectory, outputPath, spec)
		if err != nil {
			return receipt, err
		}
	case "refresh_report":
		var spec ReportJob
		if err := decodeSpec(payload, &spec); err != nil {
			return receipt, err
		}
		count, err = refreshReport(ctx, client, inputDirectory, outputPath, spec)
		if err != nil {
			return receipt, err
		}
	case "pipeline":
		var spec pipeline.Spec
		if err := decodeSpec(payload, &spec); err != nil {
			return receipt, err
		}
		var result pipeline.Result
		if err := writeBundle(ctx, outputPath, func(stage string) error {
			var err error
			result, err = pipeline.Run(ctx, spec, inputDirectory, stage)
			return err
		}); err != nil {
			return receipt, err
		}
		count, pipelineResult = result.Rows, &result
	default:
		return receipt, fmt.Errorf("unsupported job kind %q", header.Kind)
	}
	return Receipt{Output: outputPath, Rows: count, OfficeCLICalls: client.Calls - callsBefore, Pipeline: pipelineResult}, nil
}

func decodeSpec(payload []byte, result any) error {
	decoder := json.NewDecoder(bytes.NewReader(payload))
	decoder.DisallowUnknownFields()
	if err := decoder.Decode(result); err != nil {
		return fmt.Errorf("decode job: %w", err)
	}
	return nil
}

func relativeTo(directory, path string) string {
	if filepath.IsAbs(path) {
		return filepath.Clean(path)
	}
	return filepath.Join(directory, path)
}

func requireExtension(path, extension string) error {
	if !strings.EqualFold(filepath.Ext(path), extension) {
		return fmt.Errorf("%q must end in %s", path, extension)
	}
	return nil
}

// writeBundle publishes an entire set of checked results at one new path.
func writeBundle(ctx context.Context, destination string, prepare func(string) error) error {
	target, err := filepath.Abs(destination)
	if err != nil {
		return err
	}
	staged, err := os.MkdirTemp(filepath.Dir(target), ".officerelay-")
	if err != nil {
		return err
	}
	published := false
	defer func() {
		if !published {
			os.RemoveAll(staged)
		}
	}()
	if err := prepare(staged); err != nil {
		return err
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if err := publish.MoveNew(staged, target); err != nil {
		return fmt.Errorf("publish results to %s: %w", destination, err)
	}
	published = true
	return nil
}
