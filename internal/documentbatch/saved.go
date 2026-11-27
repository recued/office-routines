package documentbatch

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"os"
	"path/filepath"
	"reflect"
	"strings"
	"time"

	"officeroutines/internal/data"
	"officeroutines/internal/officecli"
	"officeroutines/internal/staging"
)

// Saved executes against a private copy. Only a complete, reopened batch can
// replace the locked file. A legacy OfficeCLI that saves partial batches still
// operates on the copy.
func Saved(ctx context.Context, request Request) Outcome {
	ctx, cancel := context.WithTimeout(ctx, 2*time.Minute)
	defer cancel()
	commands := make([]map[string]any, 0, len(request.Commands)+1)
	for i, cmd := range request.Commands {
		raw, err := cmd.officeCommand()
		if err != nil {
			return Outcome{Status: Failed, FailedStep: i + 1, Message: err.Error()}
		}
		if strings.EqualFold(filepath.Ext(request.File), ".xlsx") && cmd.Command == "set" {
			if _, err := cmd.liveCells(); err == nil {
				value := raw["props"].(map[string]any)["value"]
				if value == "" {
					value = nil
				}
				raw["props"] = officecli.CellProperties(value)
			}
		}
		commands = append(commands, raw)
	}
	writes := request.Writes()
	var verification []map[string]any
	if writes {
		verification = verificationCommands(request.Commands)
		commands = append(commands, verification...)
	}
	client := &officecli.Client{}
	var result Outcome
	edit := func(working string) error {
		result = runCommands(ctx, client, working, commands)
		if result.Status != Verified {
			if result.FailedStep > len(request.Commands) {
				result.FailedStep = 0
			}
			return fmt.Errorf("%s", result.Message)
		}
		if writes {
			expected := result.Results[len(request.Commands):]
			result.Results = result.Results[:len(request.Commands)]
			reopened := runCommands(ctx, client, working, verification)
			if reopened.Status != Verified || !sameReadback(expected, reopened.Results) {
				result = Outcome{Status: Failed, Message: "the saved Office document failed readback verification"}
				return fmt.Errorf("%s", result.Message)
			}
		}
		return nil
	}
	if writes {
		if err := staging.EditOfficeFile(ctx, request.File, edit); err != nil {
			status := Failed
			if result.Status != "" {
				status = RolledBack
			}
			return Outcome{Status: status, FailedStep: result.FailedStep, Message: err.Error()}
		}
		return result
	}
	directory, err := os.MkdirTemp("", ".ofrt-batch-read-")
	if err != nil {
		return Outcome{Status: Failed, Message: err.Error()}
	}
	defer os.RemoveAll(directory)
	working := filepath.Join(directory, filepath.Base(request.File))
	if err := data.CopySaved(ctx, request.File, working); err != nil {
		return Outcome{Status: Failed, Message: err.Error()}
	}
	_ = edit(working)
	return result
}

func verificationCommands(commands []Command) []map[string]any {
	verification := []map[string]any{{"command": "view", "mode": "outline"}}
	for _, command := range commands {
		switch command.Command {
		case "add", "remove", "move", "swap":
			// Structural commands may move or remove earlier element paths.
			return verification
		}
	}
	targets := make(map[string]bool)
	for _, command := range commands {
		if command.Command == "set" && !targets[command.Path] {
			targets[command.Path] = true
			verification = append(verification, map[string]any{"command": "get", "path": command.Path, "depth": 0})
		}
	}
	return verification
}

func sameReadback(expected, reopened []json.RawMessage) bool {
	if len(expected) != len(reopened) {
		return false
	}
	for i := range expected {
		if bytes.Equal(expected[i], reopened[i]) {
			continue
		}
		var a, b any
		if json.Unmarshal(expected[i], &a) != nil || json.Unmarshal(reopened[i], &b) != nil {
			return false
		}
		if i == 0 {
			a, b = outlineBody(a), outlineBody(b)
		}
		if !reflect.DeepEqual(a, b) {
			return false
		}
	}
	return true
}

func outlineBody(value any) any {
	text, ok := value.(string)
	if ok && strings.HasPrefix(text, "File: ") {
		// OfficeCLI can render its own temporary filename while it is saving.
		_, body, _ := strings.Cut(text, "\n")
		return body
	}
	return value
}

func runCommands(ctx context.Context, client *officecli.Client, file string, commands []map[string]any) Outcome {
	payload, err := json.Marshal(commands)
	if err != nil {
		return Outcome{Status: Failed, Message: err.Error()}
	}
	reply, runErr := client.BatchCommands(ctx, file, payload, MaxBytes)
	var response struct {
		Success bool `json:"success"`
		Data    struct {
			Results []struct {
				Index   *int            `json:"index"`
				Success bool            `json:"success"`
				Error   string          `json:"error"`
				Output  json.RawMessage `json:"output"`
			} `json:"results"`
		} `json:"data"`
	}
	if err := json.Unmarshal(reply, &response); err == nil {
		for _, item := range response.Data.Results {
			if !item.Success && item.Index != nil && *item.Index >= 0 && *item.Index < len(commands) {
				message := item.Error
				if message == "" {
					message = "OfficeCLI refused the batch command"
				}
				return Outcome{Status: Failed, FailedStep: *item.Index + 1, Message: message}
			}
		}
		if runErr == nil && response.Success && len(response.Data.Results) == len(commands) {
			results := make([]json.RawMessage, len(commands))
			for i, item := range response.Data.Results {
				if !item.Success || item.Index == nil || *item.Index != i {
					return Outcome{Status: Failed, Message: "OfficeCLI returned incomplete batch results"}
				}
				results[i] = item.Output
			}
			return Outcome{Status: Verified, Results: results}
		}
	}
	message := "OfficeCLI returned incomplete batch results"
	if runErr != nil {
		message = runErr.Error()
	}
	return Outcome{Status: Failed, Message: message}
}
