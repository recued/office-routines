package main

import (
	"context"
	"errors"
	"flag"
	"fmt"
	"os"
	"os/exec"
	"os/signal"
	"path/filepath"
	"runtime"
	"strings"

	"officeroutines/internal/agentsetup"
	"officeroutines/internal/appconfig"
	"officeroutines/internal/filescope"
	"officeroutines/internal/officecli"
)

var agentSetupUsage = `Usage: ofrt job mcp install <app> [--excel connection.json] [--recipes directory] [--allow-folder directory ...]
       ofrt job mcp uninstall <app>
       ofrt job mcp list
Apps: ` + agentsetup.Keys()

// runAgentSetup adds OfficeRoutines to an AI agent app's MCP setup, removes
// it, or lists where it is set up.
func runAgentSetup(action string, args []string) int {
	if len(args) > 0 && (args[0] == "-h" || args[0] == "--help") {
		fmt.Fprintln(os.Stdout, agentSetupUsage)
		return 0
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt)
	defer stop()
	system, err := agentsetup.Local()
	if err != nil {
		return recipeResult(nil, err)
	}
	switch action {
	case "list":
		if len(args) != 0 {
			fmt.Fprintln(os.Stderr, agentSetupUsage)
			return 2
		}
		return recipeResult(agentsetup.List(ctx, system), nil)
	case "uninstall":
		if len(args) != 1 || strings.HasPrefix(args[0], "-") {
			fmt.Fprintln(os.Stderr, agentSetupUsage)
			return 2
		}
		return recipeResult(agentsetup.Uninstall(ctx, system, args[0]))
	}
	if len(args) == 0 || strings.HasPrefix(args[0], "-") {
		fmt.Fprintln(os.Stderr, agentSetupUsage)
		return 2
	}
	flags := flag.NewFlagSet("ofrt job mcp install "+args[0], flag.ContinueOnError)
	excel := flags.String("excel", "", "Office companion connection file, found by itself when the companion runs")
	recipes := flags.String("recipes", "", "directory for saved Office recipes")
	var folders []string
	flags.Func("allow-folder", "limit saved-file access to this directory (repeatable)", func(path string) error {
		if path == "" {
			return fmt.Errorf("choose a directory")
		}
		folders = append(folders, path)
		return nil
	})
	if err := flags.Parse(args[1:]); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() != 0 {
		fmt.Fprintln(os.Stderr, agentSetupUsage)
		return 2
	}
	command, err := installedCommand()
	if err != nil {
		return recipeResult(nil, err)
	}
	server, notes, err := setupServer(command, *excel, *recipes, folders, runtime.GOOS)
	if err != nil {
		return recipeResult(nil, err)
	}
	result, err := agentsetup.Install(ctx, system, args[0], server)
	result.Notes = notes
	return recipeResult(result, err)
}

// installedCommand names this ofrt the way an app should start it: by the
// PATH entry that runs this same file, since a Homebrew link outlives an
// upgrade, or else by its own path.
func installedCommand() (string, error) {
	self, err := os.Executable()
	if err != nil {
		return "", err
	}
	if strings.Contains(self, string(filepath.Separator)+"go-build") {
		return "", errors.New("run this from an installed ofrt, not from go run")
	}
	if found, err := exec.LookPath("ofrt"); err == nil {
		if found, err = filepath.Abs(found); err == nil && sameFile(found, self) {
			return found, nil
		}
	}
	return self, nil
}

func sameFile(a, b string) bool {
	first, err := os.Stat(a)
	if err != nil {
		return false
	}
	second, err := os.Stat(b)
	return err == nil && os.SameFile(first, second)
}

// setupServer is how an app starts this ofrt. It passes the companion's
// connection file when there is one, so the agent can reach documents open in
// Office, and the OfficeCLI that doctor finds, since an app started from the
// Dock or Start menu may not have this shell's PATH.
func setupServer(command, excel, recipes string, folders []string, goos string) (agentsetup.Server, []string, error) {
	server := agentsetup.Server{Command: command, Args: []string{"job", "mcp"}}
	var notes []string
	if excel == "" {
		excel = appconfig.Env("EXCEL_CONNECTION")
	}
	if excel == "" {
		if excel = companionConnection(goos); excel == "" {
			notes = append(notes, "No Office companion was found, so the agent can work with saved files but not with documents "+
				"open in Office. Start the companion, then run this again, or add --excel.")
		}
	} else {
		path, err := filepath.Abs(excel)
		if err != nil {
			return agentsetup.Server{}, nil, err
		}
		if _, err := os.Stat(path); err != nil {
			return agentsetup.Server{}, nil, fmt.Errorf("the companion connection file: %w", err)
		}
		excel = path
	}
	if excel != "" {
		server.Args = append(server.Args, "--excel", excel)
	}
	if recipes != "" {
		path, err := filepath.Abs(recipes)
		if err != nil {
			return agentsetup.Server{}, nil, err
		}
		server.Args = append(server.Args, "--recipes", path)
	}
	if len(folders) == 0 {
		notes = append(notes, "The agent can open any file this account can. Add --allow-folder to limit it to chosen folders.")
	}
	for i, folder := range folders {
		path, err := filepath.Abs(folder)
		if err != nil {
			return agentsetup.Server{}, nil, err
		}
		folders[i] = path
	}
	if _, err := filescope.New(folders); err != nil {
		return agentsetup.Server{}, nil, err
	}
	for _, folder := range folders {
		server.Args = append(server.Args, "--allow-folder", folder)
	}
	if path, err := officecli.Resolve(); err == nil {
		if path, err = filepath.Abs(path); err == nil {
			server.Env = map[string]string{"OFRT_OFFICECLI": path}
		}
	}
	if server.Env == nil {
		notes = append(notes, "OfficeCLI was not found. Recipes and document commands need it: install OfficeCLI, then run this again.")
	}
	return server, notes, nil
}

// companionConnection finds the connection file the Office companion writes
// for its default port, or returns "" when there is none.
func companionConnection(goos string) string {
	var path string
	switch goos {
	case "darwin":
		state := appconfig.Env("MAC_STATE")
		if state == "" {
			var err error
			if state, err = appconfig.UserPath(""); err != nil {
				return ""
			}
		}
		port := appconfig.Env("MAC_PORT")
		if port == "" {
			port = "8765"
		}
		path = filepath.Join(state, "connection-"+port+".json")
	case "windows":
		local := os.Getenv("LOCALAPPDATA")
		if local == "" {
			return ""
		}
		state := filepath.Join(local, "OfficeRoutines", "pilot")
		if legacy := filepath.Join(local, "OfficeRelay", "pilot"); exists(legacy) {
			state = legacy
		}
		path = filepath.Join(state, "connection.json")
	}
	if path == "" || !exists(path) {
		return ""
	}
	return path
}

func exists(path string) bool {
	_, err := os.Lstat(path)
	return err == nil
}
