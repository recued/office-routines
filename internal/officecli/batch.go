package officecli

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"regexp"
	"strings"
)

type Client struct {
	Path  string
	Calls int
}

type Edit struct {
	Command string         `json:"command"`
	Path    string         `json:"path"`
	Type    string         `json:"type,omitempty"`
	Props   map[string]any `json:"props,omitempty"`
}

// CellProperties preserves a scalar's type through OfficeCLI's prop parser.
func CellProperties(value any) map[string]any {
	switch value.(type) {
	case nil:
		return map[string]any{"clear": true}
	case float64:
		return map[string]any{"value": value, "type": "number"}
	case bool:
		return map[string]any{"value": value, "type": "boolean"}
	case string:
		return map[string]any{"value": value, "type": "string"}
	}
	return nil
}

func (client *Client) Create(ctx context.Context, file string) error {
	_, err := client.run(ctx, nil, "create", file)
	return err
}

func (client *Client) Merge(ctx context.Context, template, output string, fields map[string]string) error {
	data, err := os.CreateTemp(filepath.Dir(output), ".ofrt-merge-*.json")
	if err != nil {
		return err
	}
	defer os.Remove(data.Name())
	encodeErr := json.NewEncoder(data).Encode(fields)
	closeErr := data.Close()
	if encodeErr != nil {
		return encodeErr
	}
	if closeErr != nil {
		return closeErr
	}
	result, err := client.run(ctx, nil, "merge", template, output, "--data", data.Name(), "--json")
	if err != nil {
		return err
	}
	var response struct {
		Success bool `json:"success"`
		Data    struct {
			ReplacedKeys           int      `json:"replacedKeys"`
			UnresolvedPlaceholders []string `json:"unresolvedPlaceholders"`
		} `json:"data"`
	}
	if err := json.Unmarshal(result, &response); err != nil {
		return fmt.Errorf("decode OfficeCLI merge response: %w", err)
	}
	if !response.Success || response.Data.ReplacedKeys == 0 ||
		len(response.Data.UnresolvedPlaceholders) > 0 {
		return fmt.Errorf("OfficeCLI merge left unfilled fields in %s", filepath.Base(output))
	}
	return nil
}

func (client *Client) Batch(ctx context.Context, file string, edits []Edit) error {
	payload, err := json.Marshal(edits)
	if err != nil {
		return err
	}
	output, err := client.run(ctx, payload, "batch", file, "--json")
	if err != nil {
		return err
	}
	var response struct {
		Success bool `json:"success"`
		Data    struct {
			Summary struct {
				Failed    int `json:"failed"`
				Succeeded int `json:"succeeded"`
			} `json:"summary"`
		} `json:"data"`
	}
	if err := json.Unmarshal(output, &response); err != nil {
		return fmt.Errorf("decode OfficeCLI batch response: %w", err)
	}
	if !response.Success || response.Data.Summary.Failed > 0 ||
		response.Data.Summary.Succeeded != len(edits) {
		return fmt.Errorf("OfficeCLI batch returned incomplete results for %s", file)
	}
	return nil
}

// BatchCommands runs a validated batch on a caller-owned working file. Keep
// stdout on failure because OfficeCLI reports the failed command there.
func (client *Client) BatchCommands(ctx context.Context, file string, payload []byte, outputLimit int) ([]byte, error) {
	return client.runOutput(ctx, payload, outputLimit, "batch", file, "--stop-on-error", "--json")
}

var elementName = regexp.MustCompile(`^[a-zA-Z0-9][a-zA-Z0-9_-]{0,63}$`)

func (client *Client) DocumentHelp(ctx context.Context, format, element string) (json.RawMessage, error) {
	switch format {
	case "xlsx", "docx", "pptx":
	default:
		return nil, fmt.Errorf("choose xlsx, docx, or pptx")
	}
	args := []string{"help", format}
	if element != "" {
		if !elementName.MatchString(element) {
			return nil, fmt.Errorf("choose an OfficeCLI element name")
		}
		args = append(args, element, "--json")
	}
	output, err := client.runOutput(ctx, nil, 256<<10, args...)
	if err != nil {
		return nil, err
	}
	if json.Valid(output) {
		return output, nil
	}
	return json.Marshal(strings.TrimSpace(string(output)))
}

func (client *Client) run(ctx context.Context, stdin []byte, args ...string) ([]byte, error) {
	return client.runOutput(ctx, stdin, 0, args...)
}

func (client *Client) runOutput(ctx context.Context, stdin []byte, limit int, args ...string) ([]byte, error) {
	if client.Path == "" {
		path, err := Resolve()
		if err != nil {
			return nil, err
		}
		client.Path = path
	}
	client.Calls++
	command, err := backendCommand(ctx, client.Path, args...)
	if err != nil {
		return nil, fmt.Errorf("OfficeCLI %s: %w", args[0], err)
	}
	// These calls own a private working file and verify the persisted result.
	command.Env = append(command.Environ(), "OFFICECLI_NO_AUTO_RESIDENT=1")
	if stdin != nil {
		command.Stdin = bytes.NewReader(stdin)
	}
	stdout, stderr := capturedOutput{limit: limit}, capturedOutput{limit: limit}
	command.Stdout, command.Stderr = &stdout, &stderr
	err = command.Run()
	output := stdout.buffer.Bytes()
	if stdout.exceeded {
		return nil, fmt.Errorf("OfficeCLI %s exceeded the batch response size limit", args[0])
	}
	if err != nil {
		detail := strings.TrimSpace(stderr.buffer.String())
		if detail == "" && limit == 0 {
			detail = strings.TrimSpace(string(output))
		}
		return output, fmt.Errorf("OfficeCLI %s: %w (%s)", args[0], err, detail)
	}
	return output, nil
}

type capturedOutput struct {
	buffer   bytes.Buffer
	limit    int
	exceeded bool
}

func (output *capturedOutput) Write(data []byte) (int, error) {
	if output.limit != 0 && len(data) > output.limit-output.buffer.Len() {
		output.exceeded = true
		_, _ = output.buffer.Write(data[:output.limit-output.buffer.Len()])
		return len(data), nil
	}
	return output.buffer.Write(data)
}
