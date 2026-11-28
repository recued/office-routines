package main

import (
	"os"
	"path/filepath"
	"runtime"
	"slices"
	"strings"
	"testing"
)

func TestAnAgentStartsOfrtWithTheCompanionAndOfficeCLIItFound(t *testing.T) {
	if runtime.GOOS == "windows" {
		t.Skip("the stand-in OfficeCLI is a shell script")
	}
	root := t.TempDir()
	officeCLI := filepath.Join(root, "officecli")
	if err := os.WriteFile(officeCLI, []byte("#!/bin/sh\necho 1.0.163\n"), 0o700); err != nil {
		t.Fatal(err)
	}
	t.Setenv("OFRT_OFFICECLI", officeCLI)
	t.Setenv("OFRT_EXCEL_CONNECTION", "")
	state := filepath.Join(root, "state")
	t.Setenv("OFRT_MAC_STATE", state)
	t.Setenv("OFRT_MAC_PORT", "")
	reports := filepath.Join(root, "reports")
	for _, folder := range []string{state, reports} {
		if err := os.MkdirAll(folder, 0o755); err != nil {
			t.Fatal(err)
		}
	}

	// Without a running companion, the agent gets saved files only, and is told so.
	server, notes, err := setupServer("/opt/homebrew/bin/ofrt", "", "", nil, "darwin")
	if err != nil {
		t.Fatal(err)
	}
	if !slices.Equal(server.Args, []string{"job", "mcp"}) || server.Env["OFRT_OFFICECLI"] != officeCLI ||
		len(notes) != 2 || !strings.Contains(notes[0], "No Office companion") || !strings.Contains(notes[1], "--allow-folder") {
		t.Fatalf("server = %+v, notes = %q", server, notes)
	}

	// The companion's connection file for its port is found, and folders become absolute.
	connection := filepath.Join(state, "connection-9100.json")
	if err := os.WriteFile(connection, []byte("{}"), 0o600); err != nil {
		t.Fatal(err)
	}
	t.Setenv("OFRT_MAC_PORT", "9100")
	t.Chdir(root)
	server, notes, err = setupServer("/opt/homebrew/bin/ofrt", "", "recipes", []string{"reports"}, "darwin")
	if err != nil {
		t.Fatal(err)
	}
	want := []string{"job", "mcp", "--excel", connection, "--recipes", filepath.Join(root, "recipes"), "--allow-folder", reports}
	if !slices.Equal(server.Args, want) || len(notes) != 0 {
		t.Fatalf("server = %+v, notes = %q", server, notes)
	}
	if companionConnection("linux") != "" {
		t.Fatal("Linux has no companion")
	}

	// A folder or connection file that is not there is refused.
	if _, _, err := setupServer("/opt/homebrew/bin/ofrt", "", "", []string{"missing"}, "darwin"); err == nil {
		t.Fatal("a missing folder was accepted")
	}
	if _, _, err := setupServer("/opt/homebrew/bin/ofrt", "nowhere.json", "", nil, "darwin"); err == nil {
		t.Fatal("a missing connection file was accepted")
	}

	// Without OfficeCLI the agent is still set up, and told what it lacks.
	t.Setenv("OFRT_OFFICECLI", filepath.Join(root, "no-officecli"))
	server, notes, err = setupServer("/opt/homebrew/bin/ofrt", "", "", nil, "darwin")
	if err != nil || server.Env != nil || !strings.Contains(strings.Join(notes, " "), "OfficeCLI was not found") {
		t.Fatalf("server = %+v, notes = %q, %v", server, notes, err)
	}
}

func TestAnInstallFromGoRunIsRefused(t *testing.T) {
	// A test binary lives in the go-build cache, like one from go run.
	if _, err := installedCommand(); err == nil || !strings.Contains(err.Error(), "installed ofrt") {
		t.Fatalf("installedCommand = %v", err)
	}
}
