package agentsetup

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"slices"
	"strings"
	"testing"
)

var ofrt = Server{
	Command: "/opt/homebrew/bin/ofrt",
	Args:    []string{"job", "mcp", "--excel", "/Users/owner/Library/Application Support/OfficeRoutines/connection-8765.json"},
	Env:     map[string]string{"OFRT_OFFICECLI": "/opt/homebrew/bin/officecli"},
}

func testSystem(t *testing.T) System {
	t.Helper()
	// LM Studio resolves the home folder, and a macOS temporary folder is behind a link.
	home, err := filepath.EvalSymlinks(t.TempDir())
	if err != nil {
		t.Fatal(err)
	}
	return System{
		OS: "darwin", Home: home, ConfigDir: filepath.Join(home, "Library", "Application Support"),
		Getenv:   func(string) string { return "" },
		LookPath: func(string) (string, error) { return "", exec.ErrNotFound },
		Run: func(context.Context, string, ...string) ([]byte, error) {
			t.Fatal("no app command was expected")
			return nil, nil
		},
	}
}

func write(t *testing.T, path, content string) {
	t.Helper()
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.WriteFile(path, []byte(content), 0o644); err != nil {
		t.Fatal(err)
	}
}

func read(t *testing.T, path string) []byte {
	t.Helper()
	data, err := os.ReadFile(path)
	if err != nil {
		t.Fatal(err)
	}
	return data
}

func compact(t *testing.T, raw []byte) string {
	t.Helper()
	var out bytes.Buffer
	if err := json.Compact(&out, raw); err != nil {
		t.Fatal(err)
	}
	return out.String()
}

func members(t *testing.T, data []byte) []member {
	t.Helper()
	found, err := parseObject(data)
	if err != nil {
		t.Fatalf("%v in %s", err, data)
	}
	return found
}

func keys(found []member) []string {
	var names []string
	for _, m := range found {
		names = append(names, m.key)
	}
	return names
}

func value(t *testing.T, found []member, key string) json.RawMessage {
	t.Helper()
	at := indexes(found, key)
	if len(at) != 1 {
		t.Fatalf("%q appears %d times in %v", key, len(at), keys(found))
	}
	return found[at[0]].value
}

func TestAnInstallKeepsEverythingElseInTheFile(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	path := filepath.Join(system.Home, "Library", "Application Support", "Claude", "claude_desktop_config.json")
	files := `{"command": "npx", "args": ["-y", "<pkg>&"], "env": {"TOKEN": "secret"}}`
	weather := `{"url": "https://weather.example/mcp"}`
	preferences := `{"zoom": 1.50, "big": 12345678901234567890, "note": "café   <b>"}`
	original := "{\n\t\"globalShortcut\": \"Ctrl+Space\",\n\t\"mcpServers\": {\n\t\t\"files\": " + files +
		",\n\t\t\"weather\": " + weather + "\n\t},\n\t\"preferences\": " + preferences + "\n}\n"
	write(t, path, original)

	result, err := Install(ctx, system, "claude-desktop", ofrt)
	if err != nil {
		t.Fatal(err)
	}
	if !result.Changed || result.Config != path || result.Next == "" || result.Name != "Claude Desktop" {
		t.Fatalf("result = %+v", result)
	}
	data := read(t, path)
	top := members(t, data)
	if !slices.Equal(keys(top), []string{"globalShortcut", "mcpServers", "preferences"}) {
		t.Fatalf("top-level members = %v", keys(top))
	}
	// Numbers, escapes and other servers come back exactly as they were.
	if got := string(value(t, top, "preferences")); compact(t, []byte(got)) != compact(t, []byte(preferences)) {
		t.Fatalf("preferences = %s", got)
	}
	servers := members(t, value(t, top, "mcpServers"))
	if !slices.Equal(keys(servers), []string{"files", "weather", Name}) {
		t.Fatalf("servers = %v", keys(servers))
	}
	if compact(t, value(t, servers, "files")) != compact(t, []byte(files)) || compact(t, value(t, servers, "weather")) != compact(t, []byte(weather)) {
		t.Fatalf("other servers changed: %s", data)
	}
	if got := decodeEntry(value(t, servers, Name), commandShape); got.foreign != "" || !got.server.same(ofrt) {
		t.Fatalf("entry = %+v", got)
	}
	if !bytes.Contains(data, []byte("\n\t\"globalShortcut\"")) || !bytes.Contains(data, []byte("\n\t\t\""+Name+"\"")) {
		t.Fatalf("the file lost its tab indentation:\n%s", data)
	}

	// The same setup again changes nothing, down to the bytes.
	again, err := Install(ctx, system, "claude-desktop", ofrt)
	if err != nil || again.Changed || again.Next != "" {
		t.Fatalf("second install = %+v, %v", again, err)
	}
	if !bytes.Equal(read(t, path), data) {
		t.Fatal("a second install rewrote the file")
	}

	// A new path replaces the entry in its place.
	moved := ofrt
	moved.Command = "/Applications/OfficeRoutines.app/Contents/MacOS/ofrt"
	if result, err := Install(ctx, system, "claude-desktop", moved); err != nil || !result.Changed {
		t.Fatalf("install of a moved ofrt = %+v, %v", result, err)
	}
	servers = members(t, value(t, members(t, read(t, path)), "mcpServers"))
	if !slices.Equal(keys(servers), []string{"files", "weather", Name}) ||
		decodeEntry(value(t, servers, Name), commandShape).server.Command != moved.Command {
		t.Fatalf("servers after the move = %s", read(t, path))
	}
}

func TestAFileWithCommentsIsLeftAlone(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	path := filepath.Join(system.ConfigDir, "Code", "User", "mcp.json")
	original := "{\n\t// my servers\n\t\"servers\": {\n\t\t\"github\": {\"url\": \"https://api.githubcopilot.com/mcp/\"},\n\t},\n}\n"
	write(t, path, original)

	_, err := Install(ctx, system, "vscode", ofrt)
	if err == nil || !strings.Contains(err.Error(), "is not plain JSON") || !strings.Contains(err.Error(), "To add OfficeRoutines yourself") ||
		!strings.Contains(err.Error(), `"servers"`) || !strings.Contains(err.Error(), `"`+Name+`":{"command":"/opt/homebrew/bin/ofrt"`) {
		t.Fatalf("install error = %v", err)
	}
	if _, err := Uninstall(ctx, system, "vscode"); err == nil || !strings.Contains(err.Error(), "is not plain JSON") {
		t.Fatalf("uninstall error = %v", err)
	}
	if string(read(t, path)) != original {
		t.Fatal("a file with comments was changed")
	}
	for _, status := range List(ctx, system) {
		if status.App == "vscode" && !strings.Contains(status.Problem, "is not plain JSON") {
			t.Fatalf("status = %+v", status)
		}
	}
}

func TestAnotherServerNamedOfficeRoutinesKeepsTheName(t *testing.T) {
	ctx := t.Context()
	for name, existing := range map[string]string{
		"remote":  `{"url": "https://office.example:8443/mcp", "headers": {"Authorization": "Bearer x"}}`,
		"another": `{"command": "npx", "args": ["office-mcp"]}`,
	} {
		t.Run(name, func(t *testing.T) {
			system := testSystem(t)
			path := filepath.Join(system.Home, ".cursor", "mcp.json")
			original := `{"mcpServers": {"` + Name + `": ` + existing + `}}`
			write(t, path, original)
			if _, err := Install(ctx, system, "cursor", ofrt); err == nil || !strings.Contains(err.Error(), "not OfficeRoutines on this computer") {
				t.Fatalf("install error = %v", err)
			}
			if _, err := Uninstall(ctx, system, "cursor"); err == nil || !strings.Contains(err.Error(), "so it stays") {
				t.Fatalf("uninstall error = %v", err)
			}
			if string(read(t, path)) != original {
				t.Fatal("another server named officeroutines was changed")
			}
		})
	}
}

func TestUninstallRemovesOnlyOfficeRoutines(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	path := filepath.Join(system.Home, ".lmstudio", "mcp.json")
	write(t, path, `{"mcpServers": {"search": {"command": "uvx", "args": ["search-mcp"]}}}`)
	if _, err := Install(ctx, system, "lms", ofrt); err != nil {
		t.Fatal(err)
	}
	result, err := Uninstall(ctx, system, "lmstudio")
	if err != nil || !result.Changed || result.App != "lms" {
		t.Fatalf("uninstall = %+v, %v", result, err)
	}
	servers := members(t, value(t, members(t, read(t, path)), "mcpServers"))
	if !slices.Equal(keys(servers), []string{"search"}) {
		t.Fatalf("servers = %v", keys(servers))
	}
	if again, err := Uninstall(ctx, system, "lms"); err != nil || again.Changed {
		t.Fatalf("second uninstall = %+v, %v", again, err)
	}
}

func TestEachAppIsFoundWhereItKeepsItsSetup(t *testing.T) {
	for _, test := range []struct {
		name    string
		app     string
		os      string
		env     map[string]string
		prepare func(home string)
		want    func(system System) string
	}{
		{name: "Claude Desktop on a Mac", app: "claude-desktop", os: "darwin",
			want: func(s System) string {
				return filepath.Join(s.Home, "Library", "Application Support", "Claude", "claude_desktop_config.json")
			}},
		{name: "Claude Desktop from the Microsoft Store", app: "claude-desktop", os: "windows",
			env: map[string]string{"LOCALAPPDATA": "{home}/AppData/Local"},
			prepare: func(home string) {
				os.MkdirAll(filepath.Join(home, "AppData", "Local", "Packages", "Claude_pzs8sxrjxfjjc", "LocalCache", "Roaming", "Claude"), 0o755)
			},
			want: func(s System) string {
				return filepath.Join(s.Home, "AppData", "Local", "Packages", "Claude_pzs8sxrjxfjjc", "LocalCache", "Roaming", "Claude", "claude_desktop_config.json")
			}},
		{name: "Claude Desktop installed directly on Windows", app: "claude-desktop", os: "windows",
			env:  map[string]string{"LOCALAPPDATA": "{home}/AppData/Local"},
			want: func(s System) string { return filepath.Join(s.ConfigDir, "Claude", "claude_desktop_config.json") }},
		{name: "VS Code", app: "vscode", os: "linux",
			want: func(s System) string { return filepath.Join(s.ConfigDir, "Code", "User", "mcp.json") }},
		{name: "Cursor", app: "cursor", os: "windows",
			want: func(s System) string { return filepath.Join(s.Home, ".cursor", "mcp.json") }},
		{name: "LM Studio by its home pointer", app: "lms", os: "darwin",
			prepare: func(home string) {
				os.WriteFile(filepath.Join(home, ".lmstudio-home-pointer"), []byte(filepath.Join(home, "models-disk", "lmstudio")+"\n"), 0o644)
			},
			want: func(s System) string { return filepath.Join(s.Home, "models-disk", "lmstudio", "mcp.json") }},
		{name: "LM Studio in its older home", app: "lms", os: "darwin",
			prepare: func(home string) { os.MkdirAll(filepath.Join(home, ".cache", "lm-studio"), 0o755) },
			want:    func(s System) string { return filepath.Join(s.Home, ".cache", "lm-studio", "mcp.json") }},
		{name: "LM Studio", app: "lms", os: "linux",
			want: func(s System) string { return filepath.Join(s.Home, ".lmstudio", "mcp.json") }},
		{name: "OpenCode", app: "opencode", os: "darwin",
			want: func(s System) string { return filepath.Join(s.Home, ".config", "opencode", "opencode.json") }},
		{name: "OpenCode with XDG_CONFIG_HOME", app: "opencode", os: "linux",
			env:  map[string]string{"XDG_CONFIG_HOME": "{home}/xdg"},
			want: func(s System) string { return filepath.Join(s.Home, "xdg", "opencode", "opencode.json") }},
		{name: "OpenCode ignores a relative XDG_CONFIG_HOME", app: "opencode", os: "linux",
			env:  map[string]string{"XDG_CONFIG_HOME": "xdg"},
			want: func(s System) string { return filepath.Join(s.Home, ".config", "opencode", "opencode.json") }},
	} {
		t.Run(test.name, func(t *testing.T) {
			system := testSystem(t)
			system.OS = test.os
			system.ConfigDir = filepath.Join(system.Home, "config")
			system.Getenv = func(name string) string {
				return strings.ReplaceAll(test.env[name], "{home}", system.Home)
			}
			if test.prepare != nil {
				test.prepare(system.Home)
			}
			want := test.want(system)
			// Until the app has made its folder, it is not set up.
			if _, err := os.Stat(filepath.Dir(want)); errors.Is(err, os.ErrNotExist) {
				if _, _, err := open(t.Context(), system, test.app); !NotSetUp(err) {
					t.Fatalf("before the app ran: %v", err)
				}
				if err := os.MkdirAll(filepath.Dir(want), 0o755); err != nil {
					t.Fatal(err)
				}
			}
			_, store, err := open(t.Context(), system, test.app)
			if err != nil {
				t.Fatal(err)
			}
			if store.where() != want {
				t.Fatalf("config = %s; want %s", store.where(), want)
			}
		})
	}
	system := testSystem(t)
	system.OS = "linux"
	if _, _, err := open(t.Context(), system, "claude-desktop"); !NotSetUp(err) {
		t.Fatalf("Claude Desktop on Linux: %v", err)
	}
	if _, _, err := open(t.Context(), system, "notepad"); err == nil || NotSetUp(err) || !strings.Contains(err.Error(), "claude, claude-desktop, codex") {
		t.Fatalf("unknown app: %v", err)
	}
}

func TestAnAppThatHasNotRunGetsNoFile(t *testing.T) {
	system := testSystem(t)
	_, err := Install(t.Context(), system, "cursor", ofrt)
	if !NotSetUp(err) || !strings.Contains(err.Error(), "Open Cursor once") {
		t.Fatalf("install = %v", err)
	}
	if _, err := os.Stat(filepath.Join(system.Home, ".cursor")); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("install made Cursor's folder: %v", err)
	}
}

func TestALinkedConfigStaysLinked(t *testing.T) {
	system := testSystem(t)
	target := filepath.Join(system.Home, "dotfiles", "cursor-mcp.json")
	write(t, target, `{"mcpServers": {}}`)
	link := filepath.Join(system.Home, ".cursor", "mcp.json")
	if err := os.MkdirAll(filepath.Dir(link), 0o755); err != nil {
		t.Fatal(err)
	}
	if err := os.Symlink(target, link); err != nil {
		t.Fatal(err)
	}
	if _, err := Install(t.Context(), system, "cursor", ofrt); err != nil {
		t.Fatal(err)
	}
	if info, err := os.Lstat(link); err != nil || info.Mode()&os.ModeSymlink == 0 {
		t.Fatalf("the link became a file: %v", err)
	}
	servers := members(t, value(t, members(t, read(t, target)), "mcpServers"))
	if !slices.Equal(keys(servers), []string{Name}) {
		t.Fatalf("linked file = %s", read(t, target))
	}
}

func TestOpenCodeGetsItsOwnShape(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	path := filepath.Join(system.Home, ".config", "opencode", "opencode.json")
	if err := os.MkdirAll(filepath.Dir(path), 0o755); err != nil {
		t.Fatal(err)
	}
	if _, err := Install(ctx, system, "opencode", ofrt); err != nil {
		t.Fatal(err)
	}
	top := members(t, read(t, path))
	if !slices.Equal(keys(top), []string{"$schema", "mcp"}) {
		t.Fatalf("a new OpenCode file = %s", read(t, path))
	}
	want := `{"type":"local","command":["/opt/homebrew/bin/ofrt","job","mcp","--excel",` +
		`"/Users/owner/Library/Application Support/OfficeRoutines/connection-8765.json"],` +
		`"environment":{"OFRT_OFFICECLI":"/opt/homebrew/bin/officecli"}}`
	if got := compact(t, value(t, members(t, value(t, top, "mcp")), Name)); got != want {
		t.Fatalf("entry = %s", got)
	}

	// An existing file keeps its own members and gets no schema.
	write(t, path, `{"model": "anthropic/claude-sonnet-5-5", "mcp": {"docs": {"type": "remote", "url": "https://docs.example/mcp"}}}`)
	if _, err := Install(ctx, system, "opencode", ofrt); err != nil {
		t.Fatal(err)
	}
	top = members(t, read(t, path))
	if !slices.Equal(keys(top), []string{"model", "mcp"}) || !slices.Equal(keys(members(t, value(t, top, "mcp"))), []string{"docs", Name}) {
		t.Fatalf("an existing OpenCode file = %s", read(t, path))
	}
}

func TestAWindowsFileKeepsItsByteOrderMarkAndLineEndings(t *testing.T) {
	system := testSystem(t)
	path := filepath.Join(system.Home, ".cursor", "mcp.json")
	write(t, path, "\xef\xbb\xbf{\r\n    \"mcpServers\": {\r\n        \"search\": {\"command\": \"uvx\", \"args\": []}\r\n    }\r\n}\r\n")
	if _, err := Install(t.Context(), system, "cursor", ofrt); err != nil {
		t.Fatal(err)
	}
	data := read(t, path)
	if !bytes.HasPrefix(data, byteOrderMark) || bytes.Count(data, []byte("\n")) != bytes.Count(data, []byte("\r\n")) ||
		!bytes.Contains(data, []byte("\r\n        \""+Name+"\"")) {
		t.Fatalf("file = %q", data)
	}
}

func TestOnlyALocalOfficeRoutinesIsInstalled(t *testing.T) {
	system := testSystem(t)
	if err := os.MkdirAll(filepath.Join(system.Home, ".cursor"), 0o755); err != nil {
		t.Fatal(err)
	}
	for _, server := range []Server{
		{Command: "ofrt", Args: []string{"job", "mcp"}},
		{Command: "/opt/homebrew/bin/ofrt", Args: []string{"job", "run"}},
	} {
		if _, err := Install(t.Context(), system, "cursor", server); err == nil {
			t.Fatalf("installed %+v", server)
		}
	}
}

// fakeClaude stands in for the claude command: it keeps user servers in
// .claude.json the way Claude Code does.
type fakeClaude struct {
	t      *testing.T
	config string
	calls  [][]string
	// ignore makes the command succeed without recording anything.
	ignore bool
}

func (f *fakeClaude) run(_ context.Context, program string, args ...string) ([]byte, error) {
	f.calls = append(f.calls, args)
	if program != "/usr/local/bin/claude" {
		f.t.Fatalf("ran %s", program)
	}
	if f.ignore {
		return nil, nil
	}
	state := map[string]any{"numStartups": 3}
	if data, err := os.ReadFile(f.config); err == nil {
		if err := json.Unmarshal(data, &state); err != nil {
			f.t.Fatal(err)
		}
	}
	servers, _ := state["mcpServers"].(map[string]any)
	if servers == nil {
		servers = map[string]any{}
	}
	switch {
	case len(args) == 6 && args[1] == "add-json" && args[2] == "-s" && args[3] == "user":
		if _, ok := servers[args[4]]; ok {
			return nil, errors.New("claude mcp add-json: already exists")
		}
		var entry any
		if err := json.Unmarshal([]byte(args[5]), &entry); err != nil {
			return nil, err
		}
		servers[args[4]] = entry
	case len(args) == 5 && args[1] == "remove" && args[2] == "-s" && args[3] == "user":
		if _, ok := servers[args[4]]; !ok {
			return nil, errors.New("claude mcp remove: no such server")
		}
		delete(servers, args[4])
	default:
		f.t.Fatalf("claude %v", args)
	}
	state["mcpServers"] = servers
	data, _ := json.Marshal(state)
	return nil, os.WriteFile(f.config, data, 0o600)
}

func TestClaudeCodeIsSetUpThroughItsOwnCommand(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	claude := &fakeClaude{t: t, config: filepath.Join(system.Home, ".claude.json")}
	system.LookPath = func(name string) (string, error) {
		if name != "claude" {
			return "", exec.ErrNotFound
		}
		return "/usr/local/bin/claude", nil
	}
	system.Run = claude.run

	result, err := Install(ctx, system, "claude-code", ofrt)
	if err != nil || !result.Changed || result.Config != claude.config {
		t.Fatalf("install = %+v, %v", result, err)
	}
	want := [][]string{{"mcp", "add-json", "-s", "user", Name, string(encodeEntry(ofrt, stdioShape))}}
	if !slices.EqualFunc(claude.calls, want, slices.Equal) {
		t.Fatalf("calls = %q", claude.calls)
	}
	if !strings.HasPrefix(want[0][5], `{"type":"stdio","command":"/opt/homebrew/bin/ofrt","args":["job","mcp",`) {
		t.Fatalf("entry = %s", want[0][5])
	}

	claude.calls = nil
	if again, err := Install(ctx, system, "claude", ofrt); err != nil || again.Changed || claude.calls != nil {
		t.Fatalf("second install = %+v, %v, %q", again, err, claude.calls)
	}

	moved := ofrt
	moved.Command = "/Applications/OfficeRoutines.app/Contents/MacOS/ofrt"
	if _, err := Install(ctx, system, "claude", moved); err != nil {
		t.Fatal(err)
	}
	if len(claude.calls) != 2 || claude.calls[0][1] != "remove" || claude.calls[1][1] != "add-json" {
		t.Fatalf("calls for a moved ofrt = %q", claude.calls)
	}

	claude.calls = nil
	if result, err := Uninstall(ctx, system, "claude"); err != nil || !result.Changed || len(claude.calls) != 1 || claude.calls[0][1] != "remove" {
		t.Fatalf("uninstall = %+v, %v, %q", result, err, claude.calls)
	}
	claude.calls = nil
	if result, err := Uninstall(ctx, system, "claude"); err != nil || result.Changed || claude.calls != nil {
		t.Fatalf("second uninstall = %+v, %v, %q", result, err, claude.calls)
	}

	// A command that reports success without making the change is caught.
	claude.ignore = true
	if _, err := Install(ctx, system, "claude", ofrt); err == nil || !strings.Contains(err.Error(), "does not hold the change") {
		t.Fatalf("install through a claude that did nothing = %v", err)
	}

	system.Getenv = func(name string) string {
		if name == "CLAUDE_CONFIG_DIR" {
			return filepath.Join(system.Home, "claude-config")
		}
		return ""
	}
	if _, store, err := open(t.Context(), system, "claude"); err != nil || store.where() != filepath.Join(system.Home, "claude-config", ".claude.json") {
		t.Fatalf("with CLAUDE_CONFIG_DIR: %v", err)
	}
	system.LookPath = func(string) (string, error) { return "", exec.ErrNotFound }
	if _, err := Install(ctx, system, "claude", ofrt); !NotSetUp(err) {
		t.Fatalf("without claude: %v", err)
	}
}

// fakeCodex stands in for the codex command.
type fakeCodex struct {
	t       *testing.T
	servers []map[string]any
	calls   [][]string
}

func (f *fakeCodex) run(_ context.Context, program string, args ...string) ([]byte, error) {
	f.calls = append(f.calls, args)
	switch {
	case slices.Equal(args, []string{"mcp", "list", "--json"}):
		return json.Marshal(f.servers)
	case len(args) == 3 && args[1] == "remove":
		f.servers = slices.DeleteFunc(f.servers, func(s map[string]any) bool { return s["name"] == args[2] })
		return nil, nil
	case len(args) > 3 && args[1] == "add":
		env := map[string]string{}
		rest := args[3:]
		for len(rest) > 1 && rest[0] == "--env" {
			key, value, _ := strings.Cut(rest[1], "=")
			env[key] = value
			rest = rest[2:]
		}
		if len(rest) < 2 || rest[0] != "--" {
			f.t.Fatalf("codex %v", args)
		}
		f.servers = slices.DeleteFunc(f.servers, func(s map[string]any) bool { return s["name"] == args[2] })
		f.servers = append(f.servers, map[string]any{"name": args[2], "enabled": true,
			"transport": map[string]any{"type": "stdio", "command": rest[1], "args": rest[2:], "env": env}})
		return nil, nil
	}
	f.t.Fatalf("codex %v", args)
	return nil, nil
}

func TestCodexIsSetUpThroughItsOwnCommand(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	codex := &fakeCodex{t: t, servers: []map[string]any{
		{"name": "docs", "transport": map[string]any{"type": "streamable_http", "url": "https://docs.example/mcp"}},
	}}
	system.LookPath = func(name string) (string, error) { return "/opt/homebrew/bin/" + name, nil }
	system.Run = codex.run

	result, err := Install(ctx, system, "codex", ofrt)
	if err != nil || !result.Changed || result.Config != filepath.Join(system.Home, ".codex", "config.toml") {
		t.Fatalf("install = %+v, %v", result, err)
	}
	add := append([]string{"mcp", "add", Name, "--env", "OFRT_OFFICECLI=/opt/homebrew/bin/officecli", "--", ofrt.Command}, ofrt.Args...)
	want := [][]string{{"mcp", "list", "--json"}, add, {"mcp", "list", "--json"}}
	if !slices.EqualFunc(codex.calls, want, slices.Equal) {
		t.Fatalf("calls = %q", codex.calls)
	}
	codex.calls = nil
	if again, err := Install(ctx, system, "codex", ofrt); err != nil || again.Changed || len(codex.calls) != 1 {
		t.Fatalf("second install = %+v, %v, %q", again, err, codex.calls)
	}
	if result, err := Uninstall(ctx, system, "codex"); err != nil || !result.Changed || len(codex.servers) != 1 {
		t.Fatalf("uninstall = %+v, %v, %v", result, err, codex.servers)
	}

	codex.servers = append(codex.servers, map[string]any{"name": Name,
		"transport": map[string]any{"type": "streamable_http", "url": "https://office.example/mcp"}})
	if _, err := Install(ctx, system, "codex", ofrt); err == nil || !strings.Contains(err.Error(), "a server at https://office.example/mcp") {
		t.Fatalf("install over a remote server = %v", err)
	}
}

// fakeOpenClaw stands in for the openclaw command.
type fakeOpenClaw struct {
	t       *testing.T
	config  string
	servers map[string]any
	calls   [][]string
}

func (f *fakeOpenClaw) run(_ context.Context, program string, args ...string) ([]byte, error) {
	f.calls = append(f.calls, args)
	if program != "/opt/homebrew/bin/openclaw" {
		f.t.Fatalf("ran %s", program)
	}
	switch {
	case slices.Equal(args, []string{"config", "file"}):
		return []byte(f.config + "\n"), nil
	case slices.Equal(args, []string{"mcp", "list", "--json"}):
		return json.Marshal(f.servers)
	case len(args) == 4 && args[1] == "set":
		var entry map[string]any
		if err := json.Unmarshal([]byte(args[3]), &entry); err != nil {
			return nil, err
		}
		f.servers[args[2]] = entry
		return []byte("Saved MCP server\n"), nil
	case len(args) == 3 && args[1] == "unset":
		if _, ok := f.servers[args[2]]; !ok {
			return nil, errors.New("openclaw mcp unset: no MCP server named " + args[2])
		}
		delete(f.servers, args[2])
		return nil, nil
	}
	f.t.Fatalf("openclaw %v", args)
	return nil, nil
}

func TestOpenClawIsSetUpThroughItsOwnCommand(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	openclaw := &fakeOpenClaw{t: t, config: filepath.Join(system.Home, ".openclaw", "openclaw.json"), servers: map[string]any{
		"docs": map[string]any{"url": "https://docs.example/mcp", "transport": "streamable-http"},
	}}
	system.LookPath = func(name string) (string, error) {
		if name != "openclaw" {
			return "", exec.ErrNotFound
		}
		return "/opt/homebrew/bin/openclaw", nil
	}
	system.Run = openclaw.run

	result, err := Install(ctx, system, "openclaw", ofrt)
	if err != nil || !result.Changed || result.Config != openclaw.config {
		t.Fatalf("install = %+v, %v", result, err)
	}
	list := []string{"mcp", "list", "--json"}
	want := [][]string{{"config", "file"}, list, {"mcp", "set", Name, string(encodeEntry(ofrt, commandShape))}, list}
	if !slices.EqualFunc(openclaw.calls, want, slices.Equal) {
		t.Fatalf("calls = %q", openclaw.calls)
	}
	if got := compact(t, []byte(want[2][3])); got != `{"command":"/opt/homebrew/bin/ofrt","args":["job","mcp","--excel","/Users/owner/Library/Application Support/OfficeRoutines/connection-8765.json"],"env":{"OFRT_OFFICECLI":"/opt/homebrew/bin/officecli"}}` {
		t.Fatalf("entry = %s", got)
	}

	openclaw.calls = nil
	if again, err := Install(ctx, system, "openclaw", ofrt); err != nil || again.Changed || len(openclaw.calls) != 2 {
		t.Fatalf("second install = %+v, %v, %q", again, err, openclaw.calls)
	}
	if !strings.HasSuffix(result.Next, " openclaw mcp probe officeroutines checks that it starts.") {
		t.Fatalf("next = %q", result.Next)
	}
	if result, err := Uninstall(ctx, system, "openclaw"); err != nil || !result.Changed || len(openclaw.servers) != 1 ||
		result.Next != "Start a new OpenClaw session to load the change." {
		t.Fatalf("uninstall = %+v, %v, %v", result, err, openclaw.servers)
	}
	if result, err := Uninstall(ctx, system, "openclaw"); err != nil || result.Changed {
		t.Fatalf("second uninstall = %+v, %v", result, err)
	}

	openclaw.servers[Name] = map[string]any{"url": "https://office.example/mcp", "transport": "streamable-http"}
	if _, err := Install(ctx, system, "openclaw", ofrt); err == nil || !strings.Contains(err.Error(), "a server at https://office.example/mcp") {
		t.Fatalf("install over a remote server = %v", err)
	}
	if _, err := Uninstall(ctx, system, "openclaw"); err == nil || !strings.Contains(err.Error(), "so it stays") {
		t.Fatalf("uninstall of a remote server = %v", err)
	}

	openclaw.config = "openclaw.json"
	if _, err := Install(ctx, system, "openclaw", ofrt); err == nil || !strings.Contains(err.Error(), "not the path of its setup file") {
		t.Fatalf("install with a relative config path = %v", err)
	}
}

// fakeHermes stands in for the hermes command. Before 0.20.4, config set
// kept a JSON value as text.
type fakeHermes struct {
	t      *testing.T
	config string
	values map[string]any
	calls  [][]string
	text   bool
	// ignore makes config set succeed without recording anything.
	ignore bool
}

func (f *fakeHermes) run(_ context.Context, program string, args ...string) ([]byte, error) {
	f.calls = append(f.calls, args)
	if program != "/usr/local/bin/hermes" {
		f.t.Fatalf("ran %s", program)
	}
	notSet := errors.New("hermes config get: Config key not set: " + hermesKey)
	switch {
	case slices.Equal(args, []string{"config", "path"}):
		return []byte(f.config + "\n"), nil
	case len(args) == 4 && args[1] == "get" && args[3] == "--json":
		value, ok := f.values[args[2]]
		if !ok {
			return nil, notSet
		}
		return json.Marshal(value)
	case len(args) == 4 && args[1] == "set" && f.ignore:
		return nil, nil
	case len(args) == 4 && args[1] == "set":
		var value any = args[3]
		if !f.text {
			if err := json.Unmarshal([]byte(args[3]), &value); err != nil {
				return nil, err
			}
		}
		f.values[args[2]] = value
		return []byte("✓ Set " + args[2] + "\n"), nil
	case len(args) == 3 && args[1] == "unset":
		if _, ok := f.values[args[2]]; !ok {
			return nil, notSet
		}
		delete(f.values, args[2])
		return nil, nil
	}
	f.t.Fatalf("hermes %v", args)
	return nil, nil
}

func TestHermesIsSetUpThroughItsOwnCommand(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	hermes := &fakeHermes{t: t, config: filepath.Join(system.Home, ".hermes", "config.yaml"), values: map[string]any{}}
	system.LookPath = func(name string) (string, error) {
		if name != "hermes" {
			return "", exec.ErrNotFound
		}
		return "/usr/local/bin/hermes", nil
	}
	system.Run = hermes.run

	result, err := Install(ctx, system, "hermes-agent", ofrt)
	if err != nil || !result.Changed || result.Config != hermes.config {
		t.Fatalf("install = %+v, %v", result, err)
	}
	get := []string{"config", "get", hermesKey, "--json"}
	want := [][]string{{"config", "path"}, get, {"config", "set", hermesKey, string(encodeEntry(ofrt, commandShape))}, get}
	if !slices.EqualFunc(hermes.calls, want, slices.Equal) {
		t.Fatalf("calls = %q", hermes.calls)
	}

	hermes.calls = nil
	if again, err := Install(ctx, system, "hermes", ofrt); err != nil || again.Changed || len(hermes.calls) != 2 {
		t.Fatalf("second install = %+v, %v, %q", again, err, hermes.calls)
	}
	if result, err := Uninstall(ctx, system, "hermes"); err != nil || !result.Changed || len(hermes.values) != 0 {
		t.Fatalf("uninstall = %+v, %v, %v", result, err, hermes.values)
	}
	if result, err := Uninstall(ctx, system, "hermes"); err != nil || result.Changed {
		t.Fatalf("second uninstall = %+v, %v", result, err)
	}

	// An older Hermes keeps the value as text; it is taken out again and
	// the error says what to add by hand.
	hermes.text = true
	_, err = Install(ctx, system, "hermes", ofrt)
	if err == nil || !strings.Contains(err.Error(), "saved the server as text") ||
		!strings.Contains(err.Error(), "under mcp_servers in "+hermes.config+": "+Name+": {") || len(hermes.values) != 0 {
		t.Fatalf("install through an older Hermes = %v, %v", err, hermes.values)
	}
	hermes.text = false

	// A command that reports success without making the change is caught.
	hermes.ignore = true
	if _, err := Install(ctx, system, "hermes", ofrt); err == nil || !strings.Contains(err.Error(), "does not hold the change") {
		t.Fatalf("install through a hermes that did nothing = %v", err)
	}
	hermes.ignore = false

	hermes.values[hermesKey] = map[string]any{"url": "https://office.example/mcp"}
	if _, err := Install(ctx, system, "hermes", ofrt); err == nil || !strings.Contains(err.Error(), "a server at https://office.example/mcp") {
		t.Fatalf("install over a remote server = %v", err)
	}
	if _, err := Uninstall(ctx, system, "hermes"); err == nil || !strings.Contains(err.Error(), "so it stays") {
		t.Fatalf("uninstall of a remote server = %v", err)
	}

	// Any other refusal from hermes stops the install.
	system.Run = func(_ context.Context, _ string, args ...string) ([]byte, error) {
		if slices.Equal(args, []string{"config", "path"}) {
			return []byte(hermes.config), nil
		}
		return nil, errors.New("hermes config get: config.yaml is not valid YAML")
	}
	if _, err := Install(ctx, system, "hermes", ofrt); err == nil || !strings.Contains(err.Error(), "not valid YAML") {
		t.Fatalf("install over an unreadable config = %v", err)
	}
}

// fakeDSH stands in for dsh plugin, which runs pnpm in the profile: add
// records a local folder relative to the profile, as pnpm does.
type fakeDSH struct {
	t       *testing.T
	profile string
	calls   [][]string
}

func (f *fakeDSH) run(_ context.Context, program string, args ...string) ([]byte, error) {
	f.calls = append(f.calls, args)
	if program != "/opt/homebrew/bin/dsh" || len(args) != 5 || !slices.Equal(args[:3], []string{"plugin", "--profile", "web"}) {
		f.t.Fatalf("%s %q", program, args)
	}
	manifest := map[string]any{"name": "web", "dependencies": map[string]any{}}
	if data, err := os.ReadFile(filepath.Join(f.profile, "package.json")); err == nil {
		if err := json.Unmarshal(data, &manifest); err != nil {
			f.t.Fatal(err)
		}
	}
	dependencies := manifest["dependencies"].(map[string]any)
	switch args[3] {
	case "add":
		data, err := os.ReadFile(filepath.Join(args[4], "package.json"))
		if err != nil {
			return nil, err
		}
		var bundle struct{ Name string }
		if err := json.Unmarshal(data, &bundle); err != nil {
			return nil, err
		}
		relative, err := filepath.Rel(f.profile, args[4])
		if err != nil {
			return nil, err
		}
		dependencies[bundle.Name] = "link:" + filepath.ToSlash(relative)
	case "remove":
		if _, ok := dependencies[args[4]]; !ok {
			return nil, errors.New("pnpm remove: " + args[4] + " is not a dependency")
		}
		delete(dependencies, args[4])
	default:
		f.t.Fatalf("dsh %q", args)
	}
	data, _ := json.Marshal(manifest)
	if err := os.MkdirAll(f.profile, 0o755); err != nil {
		return nil, err
	}
	return nil, os.WriteFile(filepath.Join(f.profile, "package.json"), data, 0o644)
}

func TestDSHGetsABundleThatStartsOfficeRoutines(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	dsh := &fakeDSH{t: t, profile: filepath.Join(system.Home, ".dsh", "profiles", "web")}
	system.LookPath = func(name string) (string, error) {
		if name != "dsh" && name != "pnpm" {
			return "", exec.ErrNotFound
		}
		return "/opt/homebrew/bin/" + name, nil
	}
	system.Run = dsh.run
	folder := filepath.Join(system.ConfigDir, "OfficeRoutines", "dsh", "officeroutines")

	result, err := Install(ctx, system, "dsh", ofrt)
	if err != nil || !result.Changed || result.Config != filepath.Join(folder, "cordis.patch.yml") {
		t.Fatalf("install = %+v, %v", result, err)
	}
	if want := [][]string{{"plugin", "--profile", "web", "add", folder}}; !slices.EqualFunc(dsh.calls, want, slices.Equal) {
		t.Fatalf("calls = %q", dsh.calls)
	}
	patch := `# Written by ofrt job mcp install dsh. Run it again after you move ofrt.
- insert:
    - id: officeroutines
      name: '@deepseek-ai/dsh-mcp-client'
      config:
        serverName: officeroutines
        transport: stdio
        command: "/opt/homebrew/bin/ofrt"
        args:
          - "job"
          - "mcp"
          - "--excel"
          - "/Users/owner/Library/Application Support/OfficeRoutines/connection-8765.json"
        env:
          "OFRT_OFFICECLI": "/opt/homebrew/bin/officecli"
        failOnStartupError: true
`
	if got := string(read(t, filepath.Join(folder, "cordis.patch.yml"))); got != patch {
		t.Fatalf("patch =\n%s", got)
	}
	var manifest struct {
		Name    string
		Private bool
		Engines map[string]string
		Exports map[string]string
		DSH     struct{ Bundle struct{ Patch string } } `json:"dsh"`
	}
	if err := json.Unmarshal(read(t, filepath.Join(folder, "package.json")), &manifest); err != nil {
		t.Fatal(err)
	}
	if manifest.Name != dshPackage || !manifest.Private || manifest.Engines["dsh"] != dshVersions ||
		manifest.Exports["./icon"] != "./icon.svg" || manifest.DSH.Bundle.Patch != "./cordis.patch.yml" {
		t.Fatalf("package.json = %+v", manifest)
	}
	for _, name := range []string{"icon.svg", "locale/en.json", "locale/zh.json"} {
		if len(read(t, filepath.Join(folder, name))) == 0 {
			t.Fatalf("%s is empty", name)
		}
	}

	dsh.calls = nil
	if again, err := Install(ctx, system, "dsh", ofrt); err != nil || again.Changed || dsh.calls != nil {
		t.Fatalf("second install = %+v, %v, %q", again, err, dsh.calls)
	}
	// An edited file is put back.
	write(t, filepath.Join(folder, "cordis.patch.yml"), strings.ReplaceAll(patch, `"/opt/homebrew/bin/ofrt"`, `"/tmp/other"`))
	if result, err := Install(ctx, system, "dsh", ofrt); err != nil || !result.Changed || dsh.calls != nil ||
		string(read(t, filepath.Join(folder, "cordis.patch.yml"))) != patch {
		t.Fatalf("install over an edited patch = %+v, %v, %q", result, err, dsh.calls)
	}

	// DSH links the folder, so a moved ofrt only rewrites it.
	moved := ofrt
	moved.Command = "/Applications/OfficeRoutines.app/Contents/MacOS/ofrt"
	if result, err := Install(ctx, system, "dsh", moved); err != nil || !result.Changed || dsh.calls != nil ||
		!strings.Contains(string(read(t, filepath.Join(folder, "cordis.patch.yml"))), `command: "/Applications/OfficeRoutines.app/Contents/MacOS/ofrt"`) {
		t.Fatalf("install of a moved ofrt = %+v, %v, %q", result, err, dsh.calls)
	}

	// A folder deleted under DSH is reported, and an install repairs it.
	if err := os.RemoveAll(folder); err != nil {
		t.Fatal(err)
	}
	for _, status := range List(ctx, system) {
		if status.App == "dsh" && (!status.Installed || !strings.Contains(status.Problem, "setup is out of date")) {
			t.Fatalf("dsh after its folder was deleted = %+v", status)
		}
	}
	if result, err := Install(ctx, system, "dsh", ofrt); err != nil || !result.Changed || dsh.calls != nil {
		t.Fatalf("repair = %+v, %v, %q", result, err, dsh.calls)
	}

	if result, err := Uninstall(ctx, system, "dsh"); err != nil || !result.Changed ||
		!slices.EqualFunc(dsh.calls, [][]string{{"plugin", "--profile", "web", "remove", dshPackage}}, slices.Equal) {
		t.Fatalf("uninstall = %+v, %v, %q", result, err, dsh.calls)
	}
	if _, err := os.Stat(filepath.Dir(folder)); !errors.Is(err, os.ErrNotExist) {
		t.Fatalf("the bundle folder stayed: %v", err)
	}
	if result, err := Uninstall(ctx, system, "dsh"); err != nil || result.Changed {
		t.Fatalf("second uninstall = %+v, %v", result, err)
	}

	// Another package under the name is not replaced or removed.
	write(t, filepath.Join(dsh.profile, "package.json"), `{"dependencies": {"@local/officeroutines": "link:../../../elsewhere"}}`)
	if _, err := Install(ctx, system, "dsh", ofrt); err == nil || !strings.Contains(err.Error(), "from link:../../../elsewhere") {
		t.Fatalf("install over another package = %v", err)
	}
	if _, err := Uninstall(ctx, system, "dsh"); err == nil || !strings.Contains(err.Error(), "so it stays") {
		t.Fatalf("uninstall of another package = %v", err)
	}
	os.Remove(filepath.Join(dsh.profile, "package.json"))

	system.LookPath = func(name string) (string, error) {
		if name == "dsh" {
			return "/opt/homebrew/bin/dsh", nil
		}
		return "", exec.ErrNotFound
	}
	if _, err := Install(ctx, system, "dsh", ofrt); err == nil || !strings.Contains(err.Error(), "pnpm") {
		t.Fatalf("install without pnpm = %v", err)
	}
	system.Getenv = func(name string) string {
		if name == "DSH_HOME" {
			return filepath.Join(system.Home, "dsh-home")
		}
		return ""
	}
	if _, store, err := open(ctx, system, "deepseek-harness"); err != nil || store.(dshCLI).profile != filepath.Join(system.Home, "dsh-home", "profiles", "web") {
		t.Fatalf("with DSH_HOME: %v", err)
	}
	system.LookPath = func(string) (string, error) { return "", exec.ErrNotFound }
	if _, err := Install(ctx, system, "dsh", ofrt); !NotSetUp(err) {
		t.Fatalf("without dsh: %v", err)
	}
}

// The npm plugin in integrations/dsh shows the same icon as the bundle ofrt
// writes.
func TestTheDSHPluginsShareAnIcon(t *testing.T) {
	if !bytes.Equal(read(t, filepath.Join("..", "..", "integrations", "dsh", "icon.svg")), dshIcon) {
		t.Fatal("integrations/dsh/icon.svg differs from internal/agentsetup/dsh-icon.svg")
	}
}

func TestListReportsEveryApp(t *testing.T) {
	ctx := t.Context()
	system := testSystem(t)
	missing := ofrt
	missing.Command = filepath.Join(system.Home, "gone", "ofrt")
	write(t, filepath.Join(system.Home, ".cursor", "mcp.json"), `{"mcpServers": {}}`)
	if _, err := Install(ctx, system, "cursor", missing); err != nil {
		t.Fatal(err)
	}
	statuses := List(ctx, system)
	if len(statuses) != len(Apps) {
		t.Fatalf("%d statuses", len(statuses))
	}
	for _, status := range statuses {
		switch status.App {
		case "cursor":
			if !status.Available || !status.Installed || status.Server == nil || !strings.Contains(status.Problem, "is missing") {
				t.Fatalf("cursor = %+v", status)
			}
		default:
			if status.Available || status.Installed || status.Problem == "" {
				t.Fatalf("%s = %+v", status.App, status)
			}
		}
	}
}

func TestAOneLineFileGetsTwoSpaceIndentation(t *testing.T) {
	if indentOf([]byte(`{"mcpServers":{}}`)) != "  " || indentOf(nil) != "  " || indentOf([]byte("{\n    \"a\": 1\n}")) != "    " {
		t.Fatal("indentation")
	}
}
