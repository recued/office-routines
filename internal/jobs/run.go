package jobs

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"strings"

	"officerelay/internal/data"
	"officerelay/internal/liveexcel"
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
	Reads          data.ReadStats   `json:"reads"`
	Pipeline       *pipeline.Result `json:"pipeline,omitempty"`
}

type Options struct {
	JobPath        string `json:"job_path" jsonschema:"Path to a versioned OfficeRelay job JSON file"`
	InputDirectory string `json:"input_directory,omitempty" jsonschema:"Directory for relative input paths. Defaults to the job file's parent directory"`
	OutputPath     string `json:"output_path,omitempty" jsonschema:"New file or directory for saved outputs. Defaults to the job's configured output"`
	Fresh          bool   `json:"fresh,omitempty" jsonschema:"Read and parse saved inputs again even if their contents match a cached projection"`
}

func Run(ctx context.Context, options Options, cache *data.Cache, excelConnection string) (Receipt, error) {
	var receipt Receipt
	jobPath, inputDirectory, outputPath := options.JobPath, options.InputDirectory, options.OutputPath
	if err := ctx.Err(); err != nil {
		return receipt, err
	}
	info, err := os.Stat(jobPath)
	if err != nil {
		return receipt, err
	}
	if !info.Mode().IsRegular() {
		return receipt, fmt.Errorf("%s is not a regular job file", jobPath)
	}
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
	if outputPath == "" && header.Output != "" {
		outputPath = relativeTo(filepath.Dir(jobPath), header.Output)
	}
	if outputPath == "" && header.Kind != "pipeline" {
		return receipt, fmt.Errorf("job requires an output path")
	}
	reader := &data.Reader{Cache: cache, Fresh: options.Fresh}
	if excelConnection != "" {
		conn := liveexcel.NewClient(excelConnection)
		defer conn.Close()
		reader.Excel = conn
	}
	client := &officecli.Client{}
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
		rows, err := compare(ctx, reader, inputDirectory, spec)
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
		count, err = generateInvoices(ctx, reader, client, inputDirectory, outputPath, spec)
		if err != nil {
			return receipt, err
		}
	case "refresh_report":
		var spec ReportJob
		if err := decodeSpec(payload, &spec); err != nil {
			return receipt, err
		}
		count, err = refreshReport(ctx, reader, client, inputDirectory, outputPath, spec)
		if err != nil {
			return receipt, err
		}
	case "pipeline":
		var spec pipeline.Spec
		if err := decodeSpec(payload, &spec); err != nil {
			return receipt, err
		}
		var result pipeline.Result
		if spec.HasLiveOutput() {
			if outputPath != "" {
				return receipt, fmt.Errorf("a live output uses the workbook and table in the job")
			}
			result, err = pipeline.Run(ctx, reader, spec, inputDirectory, "")
			if err != nil {
				return receipt, err
			}
			outputPath = result.Live.Workbook + "/" + result.Live.Table
		} else {
			if outputPath == "" {
				return receipt, fmt.Errorf("job requires an output path")
			}
			if err := writeBundle(ctx, outputPath, func(stage string) error {
				var err error
				result, err = pipeline.Run(ctx, reader, spec, inputDirectory, stage)
				return err
			}); err != nil {
				return receipt, err
			}
		}
		client.Calls += result.OfficeCLICalls
		count, pipelineResult = result.Rows, &result
	default:
		return receipt, fmt.Errorf("unsupported job kind %q", header.Kind)
	}
	return Receipt{Output: outputPath, Rows: count, OfficeCLICalls: client.Calls, Reads: reader.Stats, Pipeline: pipelineResult}, nil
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
