package officecli

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"os"
	"os/exec"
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

func (client *Client) Create(ctx context.Context, file string) error {
	_, err := client.run(ctx, nil, "create", file)
	return err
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

func (client *Client) run(ctx context.Context, stdin []byte, args ...string) ([]byte, error) {
	client.Calls++
	command := exec.CommandContext(ctx, client.Path, args...)
	// These calls own a private working file and verify the persisted result.
	command.Env = append(os.Environ(), "OFFICECLI_NO_AUTO_RESIDENT=1")
	if stdin != nil {
		command.Stdin = bytes.NewReader(stdin)
	}
	var stderr bytes.Buffer
	command.Stderr = &stderr
	output, err := command.Output()
	if err != nil {
		detail := strings.TrimSpace(stderr.String())
		if detail == "" {
			detail = strings.TrimSpace(string(output))
		}
		return nil, fmt.Errorf("OfficeCLI %s: %w (%s)", args[0], err, detail)
	}
	return output, nil
}
