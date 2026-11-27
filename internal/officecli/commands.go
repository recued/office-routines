package officecli

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os/exec"
	"strings"
)

// CommandResult is OfficeCLI's report for one item of a batch. Output is text
// for edits and views and a JSON object for get and query.
type CommandResult struct {
	Index   int             `json:"index"`
	Success bool            `json:"success"`
	Output  json.RawMessage `json:"output,omitempty"`
	Error   string          `json:"error,omitempty"`
}

// CommandSummary counts the items of one batch. RolledBack reports that a
// failed item undid every earlier item, leaving the file as it was.
type CommandSummary struct {
	Total      int  `json:"total"`
	Executed   int  `json:"executed"`
	Succeeded  int  `json:"succeeded"`
	Failed     int  `json:"failed"`
	Skipped    int  `json:"skipped"`
	RolledBack bool `json:"atomicRolledBack,omitempty"`
}

// CommandError names the batch items OfficeCLI refused.
type CommandError struct {
	File    string
	Results []CommandResult
	Summary CommandSummary
	Message string
}

func (err *CommandError) Error() string {
	var failed []string
	for _, result := range err.Results {
		if !result.Success {
			message := result.Error
			if message == "" {
				message = strings.Trim(string(result.Output), `"`)
			}
			failed = append(failed, fmt.Sprintf("command %d: %s", result.Index+1, message))
		}
	}
	if len(failed) == 0 && err.Message != "" {
		failed = append(failed, err.Message)
	}
	if len(failed) == 0 {
		failed = append(failed, "OfficeCLI did not complete the commands")
	}
	outcome := "nothing was saved"
	if !err.Summary.RolledBack && err.Summary.Succeeded > 0 {
		outcome = "check the file before retrying"
	}
	return fmt.Sprintf("%s (%s)", strings.Join(failed, "; "), outcome)
}

// Commands runs items as one OfficeCLI batch on file. OfficeCLI applies every
// item or none of them and saves the file once, in place.
func (client *Client) Commands(ctx context.Context, file string, items []map[string]any) ([]CommandResult, CommandSummary, error) {
	payload, err := json.Marshal(items)
	if err != nil {
		return nil, CommandSummary{}, err
	}
	output, runErr := client.runReport(ctx, payload, "batch", file, "--json")
	var response struct {
		Success bool `json:"success"`
		Data    struct {
			Results []CommandResult `json:"results"`
			Summary CommandSummary  `json:"summary"`
		} `json:"data"`
		Error *struct {
			Error string `json:"error"`
			Code  string `json:"code"`
		} `json:"error"`
	}
	if err := json.Unmarshal(output, &response); err != nil {
		if runErr != nil {
			return nil, CommandSummary{}, runErr
		}
		return nil, CommandSummary{}, fmt.Errorf("decode OfficeCLI batch response: %w", err)
	}
	results, summary := response.Data.Results, response.Data.Summary
	if response.Error != nil {
		return nil, summary, &CommandError{File: file, Message: response.Error.Error, Summary: CommandSummary{RolledBack: true}}
	}
	if !response.Success || runErr != nil || summary.Failed > 0 || len(results) != len(items) {
		return results, summary, &CommandError{File: file, Results: results, Summary: summary}
	}
	return results, summary, nil
}

// Help returns OfficeCLI's reference text: its verbs, a format's elements, or
// one element's properties.
func (client *Client) Help(ctx context.Context, topic ...string) (string, error) {
	output, err := client.run(ctx, nil, append([]string{"help"}, topic...)...)
	return string(output), err
}

// runReport returns standard output even when OfficeCLI exits with a failure,
// because a refused batch still reports which item failed.
func (client *Client) runReport(ctx context.Context, stdin []byte, args ...string) ([]byte, error) {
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
	command.Env = append(command.Environ(), "OFFICECLI_NO_AUTO_RESIDENT=1")
	command.Stdin = bytes.NewReader(stdin)
	var stderr bytes.Buffer
	command.Stderr = &stderr
	output, err := command.Output()
	var exit *exec.ExitError
	if err != nil && !errors.As(err, &exit) {
		return output, fmt.Errorf("OfficeCLI %s: %w", args[0], err)
	}
	if err != nil {
		detail := strings.TrimSpace(stderr.String())
		if detail == "" {
			detail = strings.TrimSpace(string(output))
		}
		return output, fmt.Errorf("OfficeCLI %s: %w (%s)", args[0], err, detail)
	}
	return output, nil
}
