// Package agentsetup adds OfficeRoutines to the MCP setup of the AI agent apps
// on this computer, removes it, and reports where it is set up.
//
// Each app keeps its MCP servers in its own place. Claude Code, Codex, Hermes
// Agent and OpenClaw are changed through their own commands. The others keep
// a JSON file, which is edited in place: every other setting and server keeps
// its value and order, and a file OfficeRoutines cannot read exactly is left
// alone.
package agentsetup

import (
	"bytes"
	"context"
	"errors"
	"fmt"
	"maps"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"slices"
	"strings"
	"time"
)

// Name is the server name OfficeRoutines takes in each app's setup.
const Name = "officeroutines"

// Server is what an app runs to start the OfficeRoutines MCP server.
type Server struct {
	Command string            `json:"command"`
	Args    []string          `json:"args"`
	Env     map[string]string `json:"env,omitempty"`
}

// local reports whether the server is a local OfficeRoutines MCP server,
// rather than another server that took the name.
func (s Server) local() bool {
	return s.Command != "" && len(s.Args) >= 2 && s.Args[0] == "job" && s.Args[1] == "mcp"
}

func (s Server) same(other Server) bool {
	return s.Command == other.Command && slices.Equal(s.Args, other.Args) && maps.Equal(s.Env, other.Env)
}

// System is what setup reads from this computer. Tests describe their own.
type System struct {
	OS        string
	Home      string
	ConfigDir string
	Getenv    func(string) string
	LookPath  func(string) (string, error)
	// Run runs an app's own command and returns what it printed.
	Run func(ctx context.Context, program string, args ...string) ([]byte, error)
}

// Local describes this computer and account.
func Local() (System, error) {
	home, err := os.UserHomeDir()
	if err != nil {
		return System{}, err
	}
	config, err := os.UserConfigDir()
	if err != nil {
		return System{}, err
	}
	return System{OS: runtime.GOOS, Home: home, ConfigDir: config, Getenv: os.Getenv, LookPath: exec.LookPath, Run: run}, nil
}

func run(ctx context.Context, program string, args ...string) ([]byte, error) {
	ctx, cancel := context.WithTimeout(ctx, time.Minute)
	defer cancel()
	command := exec.CommandContext(ctx, program, args...)
	var stdout, stderr bytes.Buffer
	command.Stdout, command.Stderr = &stdout, &stderr
	if err := command.Run(); err != nil {
		if message := strings.TrimSpace(stderr.String()); message != "" {
			return stdout.Bytes(), fmt.Errorf("%s %s: %s", filepath.Base(program), strings.Join(args[:min(2, len(args))], " "), message)
		}
		return stdout.Bytes(), err
	}
	return stdout.Bytes(), nil
}

// An App is an AI agent app OfficeRoutines can be set up in.
type App struct {
	Key     string
	Name    string
	Aliases []string
	// Next says what makes the app load a change.
	Next string
	// Check names the app's own command that starts the server to check it,
	// suggested after an install.
	Check string
	// store finds where the app keeps its servers. It may run the app's own
	// command to ask.
	store func(context.Context, System) (store, error)
}

// Apps lists the apps OfficeRoutines can be set up in. The keys and aliases
// include the ones `officecli mcp` takes.
var Apps = []App{
	{Key: "claude", Name: "Claude Code", Aliases: []string{"claude-code"},
		Next: "Start a new Claude Code session to load the change.", store: claudeCodeStore},
	{Key: "claude-desktop", Name: "Claude Desktop",
		Next: "Quit and reopen Claude Desktop to load the change.", store: claudeDesktopStore},
	{Key: "codex", Name: "Codex",
		Next: "Start a new Codex session to load the change.", store: codexStore},
	{Key: "cursor", Name: "Cursor",
		Next: "Restart Cursor to load the change.", store: cursorStore},
	{Key: "dsh", Name: "DSH", Aliases: []string{"deepseek-harness"},
		Next: "Restart DSH to load the change.", store: dshStore},
	{Key: "hermes", Name: "Hermes Agent", Aliases: []string{"hermes-agent"},
		Next:  "Run /reload-mcp in a Hermes chat, or start a new one, to load the change.",
		Check: "hermes mcp test " + Name, store: hermesStore},
	{Key: "lms", Name: "LM Studio", Aliases: []string{"lmstudio", "lm-studio"},
		Next: "Restart LM Studio to load the change.", store: lmStudioStore},
	{Key: "openclaw", Name: "OpenClaw",
		Next:  "Start a new OpenClaw session to load the change.",
		Check: "openclaw mcp probe " + Name, store: openClawStore},
	{Key: "opencode", Name: "OpenCode",
		Next: "Start a new OpenCode session to load the change.", store: openCodeStore},
	{Key: "vscode", Name: "VS Code", Aliases: []string{"code", "copilot"},
		Next: "Reload VS Code to load the change.", store: vsCodeStore},
}

// Keys names the apps for a usage message.
func Keys() string {
	keys := make([]string, len(Apps))
	for i, app := range Apps {
		keys[i] = app.Key
	}
	return strings.Join(keys, ", ")
}

func find(key string) (App, error) {
	key = strings.ToLower(strings.TrimSpace(key))
	for _, app := range Apps {
		if app.Key == key || slices.Contains(app.Aliases, key) {
			return app, nil
		}
	}
	return App{}, fmt.Errorf("OfficeRoutines cannot be set up in %q. Choose one of: %s", key, Keys())
}

// A store keeps one app's MCP servers.
type store interface {
	// where names the file the app keeps its servers in.
	where() string
	// read returns the entry named Name, or nil.
	read(ctx context.Context) (*entry, error)
	// update replaces the entry named Name with what decide returns for the
	// current one, or removes it when decide returns nil. It reports whether
	// anything changed.
	update(ctx context.Context, decide func(*entry) (*Server, error)) (bool, error)
}

// An entry is what an app has under Name.
type entry struct {
	server Server
	// foreign describes an entry that is not a local OfficeRoutines server.
	foreign string
}

// notSetUp means the app is not installed or has not run for this account.
type notSetUp struct{ reason string }

func (e notSetUp) Error() string { return e.reason }

// Result says what an install or uninstall did in one app.
type Result struct {
	App     string   `json:"app"`
	Name    string   `json:"name"`
	Config  string   `json:"config"`
	Server  *Server  `json:"server,omitempty"`
	Changed bool     `json:"changed"`
	Next    string   `json:"next,omitempty"`
	Notes   []string `json:"notes,omitempty"`
}

// Install sets the app to start server as Name, replacing an earlier
// OfficeRoutines entry. It refuses to replace a different server that took
// the name.
func Install(ctx context.Context, system System, key string, server Server) (Result, error) {
	app, store, err := open(ctx, system, key)
	if err != nil {
		return Result{}, err
	}
	if !server.local() || !filepath.IsAbs(server.Command) {
		return Result{}, fmt.Errorf("OfficeRoutines starts as an absolute ofrt path with the arguments job mcp")
	}
	changed, err := store.update(ctx, func(current *entry) (*Server, error) {
		if current != nil && current.foreign != "" {
			return nil, fmt.Errorf("%s already has a server named %s, and it is not OfficeRoutines on this computer: %s. "+
				"Remove or rename it in %s first", app.Name, Name, current.foreign, app.Name)
		}
		return &server, nil
	})
	if err != nil {
		return Result{}, err
	}
	result := Result{App: app.Key, Name: app.Name, Config: store.where(), Server: &server, Changed: changed}
	if changed {
		result.Next = app.Next
		if app.Check != "" {
			result.Next += " " + app.Check + " checks that it starts."
		}
	}
	return result, nil
}

// Uninstall removes the OfficeRoutines entry from the app. A different
// server that took the name stays.
func Uninstall(ctx context.Context, system System, key string) (Result, error) {
	app, store, err := open(ctx, system, key)
	if err != nil {
		return Result{}, err
	}
	changed, err := store.update(ctx, func(current *entry) (*Server, error) {
		if current != nil && current.foreign != "" {
			return nil, fmt.Errorf("the server named %s in %s is not OfficeRoutines on this computer, so it stays: %s",
				Name, app.Name, current.foreign)
		}
		return nil, nil
	})
	if err != nil {
		return Result{}, err
	}
	result := Result{App: app.Key, Name: app.Name, Config: store.where(), Changed: changed}
	if changed {
		result.Next = app.Next
	}
	return result, nil
}

// Status says whether OfficeRoutines is set up in one app.
type Status struct {
	App       string  `json:"app"`
	Name      string  `json:"name"`
	Config    string  `json:"config,omitempty"`
	Available bool    `json:"available"`
	Installed bool    `json:"installed"`
	Server    *Server `json:"server,omitempty"`
	Problem   string  `json:"problem,omitempty"`
}

// List reports every app, including the ones not on this computer.
func List(ctx context.Context, system System) []Status {
	statuses := make([]Status, 0, len(Apps))
	for _, app := range Apps {
		status := Status{App: app.Key, Name: app.Name}
		store, err := app.store(ctx, system)
		if err != nil {
			status.Problem = err.Error()
			statuses = append(statuses, status)
			continue
		}
		status.Available = true
		status.Config = store.where()
		switch current, err := store.read(ctx); {
		case err != nil:
			status.Problem = err.Error()
		case current == nil:
		case current.foreign != "":
			status.Problem = fmt.Sprintf("its %s server is not OfficeRoutines on this computer: %s", Name, current.foreign)
		default:
			status.Installed = true
			status.Server = &current.server
			if current.server.Command == "" {
				status.Problem = "its setup is out of date. Run ofrt job mcp install " + app.Key + " again"
			} else if _, err := os.Stat(current.server.Command); err != nil {
				status.Problem = "the ofrt it starts is missing: " + current.server.Command
			}
		}
		statuses = append(statuses, status)
	}
	return statuses
}

func open(ctx context.Context, system System, key string) (App, store, error) {
	app, err := find(key)
	if err != nil {
		return App{}, nil, err
	}
	store, err := app.store(ctx, system)
	return app, store, err
}

// NotSetUp reports whether err means the app is not on this computer.
func NotSetUp(err error) bool {
	var missing notSetUp
	return errors.As(err, &missing)
}

func describe(server Server) string {
	if server.Command == "" {
		return "an entry OfficeRoutines cannot read"
	}
	text := strings.TrimSpace(server.Command + " " + strings.Join(server.Args, " "))
	if len(text) > 120 {
		text = text[:117] + "..."
	}
	return "it starts " + text
}
