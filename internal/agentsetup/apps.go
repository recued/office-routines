package agentsetup

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"maps"
	"os"
	"path/filepath"
	"slices"
	"strings"
)

// configFile opens an app's JSON file once the app has made its folder.
func configFile(app, path, key string, shape shape, fresh ...member) (store, error) {
	folder := filepath.Dir(path)
	if info, err := os.Stat(folder); err != nil || !info.IsDir() {
		return nil, notSetUp{fmt.Sprintf("%s is not set up for this account: %s does not exist. Open %s once, then run this again",
			app, folder, app)}
	}
	return fileStore{path: path, key: key, shape: shape, fresh: fresh}, nil
}

func claudeDesktopStore(_ context.Context, system System) (store, error) {
	const file = "claude_desktop_config.json"
	switch system.OS {
	case "darwin":
		return configFile("Claude Desktop", filepath.Join(system.Home, "Library", "Application Support", "Claude", file), "mcpServers", commandShape)
	case "windows":
		// The Microsoft Store build reads its own copy of the file inside its
		// package folder, and ignores the one in %APPDATA%.
		if local := system.Getenv("LOCALAPPDATA"); local != "" {
			packaged, _ := filepath.Glob(filepath.Join(local, "Packages", "Claude_*", "LocalCache", "Roaming", "Claude"))
			switch len(packaged) {
			case 0:
			case 1:
				return configFile("Claude Desktop", filepath.Join(packaged[0], file), "mcpServers", commandShape)
			default:
				return nil, fmt.Errorf("found %d Claude Desktop packages, so OfficeRoutines did not choose one: %s",
					len(packaged), strings.Join(packaged, ", "))
			}
		}
		return configFile("Claude Desktop", filepath.Join(system.ConfigDir, "Claude", file), "mcpServers", commandShape)
	}
	return nil, notSetUp{"Claude Desktop is available for macOS and Windows only"}
}

func cursorStore(_ context.Context, system System) (store, error) {
	return configFile("Cursor", filepath.Join(system.Home, ".cursor", "mcp.json"), "mcpServers", commandShape)
}

// vsCodeStore uses the user profile's mcp.json, where `code --add-mcp` adds
// servers.
func vsCodeStore(_ context.Context, system System) (store, error) {
	return configFile("VS Code", filepath.Join(system.ConfigDir, "Code", "User", "mcp.json"), "servers", commandShape)
}

// lmStudioStore finds LM Studio's home the way LM Studio does: the folder
// named in ~/.lmstudio-home-pointer, else ~/.cache/lm-studio when it exists,
// else ~/.lmstudio.
func lmStudioStore(_ context.Context, system System) (store, error) {
	home := system.Home
	if resolved, err := filepath.EvalSymlinks(home); err == nil {
		home = resolved
	}
	studio := filepath.Join(home, ".lmstudio")
	if pointer, err := os.ReadFile(filepath.Join(home, ".lmstudio-home-pointer")); err == nil && strings.TrimSpace(string(pointer)) != "" {
		studio = strings.TrimSpace(string(pointer))
	} else if info, err := os.Stat(filepath.Join(home, ".cache", "lm-studio")); err == nil && info.IsDir() {
		studio = filepath.Join(home, ".cache", "lm-studio")
	}
	return configFile("LM Studio", filepath.Join(studio, "mcp.json"), "mcpServers", commandShape)
}

// openCodeStore uses opencode.json in OpenCode's global folder. OpenCode also
// reads opencode.jsonc there, which stays as it is.
func openCodeStore(_ context.Context, system System) (store, error) {
	config := system.Getenv("XDG_CONFIG_HOME")
	if !filepath.IsAbs(config) {
		config = filepath.Join(system.Home, ".config")
	}
	return configFile("OpenCode", filepath.Join(config, "opencode", "opencode.json"), "mcp", openCodeShape,
		member{key: "$schema", value: json.RawMessage(`"https://opencode.ai/config.json"`)})
}

// Claude Code keeps its user servers in .claude.json, which it rewrites as it
// runs, so the claude command makes each change and the file is only read.
type claudeCLI struct {
	program string
	config  string
	run     func(ctx context.Context, program string, args ...string) ([]byte, error)
}

func claudeCodeStore(_ context.Context, system System) (store, error) {
	program, err := system.LookPath("claude")
	if err != nil {
		return nil, notSetUp{"Claude Code's claude command is not on PATH. Run this again where claude runs"}
	}
	folder := system.Getenv("CLAUDE_CONFIG_DIR")
	if folder == "" {
		folder = system.Home
	}
	return claudeCLI{program: program, config: filepath.Join(folder, ".claude.json"), run: system.Run}, nil
}

func (c claudeCLI) where() string { return c.config }

func (c claudeCLI) read(context.Context) (*entry, error) {
	return readEntry(c.config, "mcpServers", stdioShape)
}

func (c claudeCLI) update(ctx context.Context, decide func(*entry) (*Server, error)) (bool, error) {
	current, err := c.read(ctx)
	if err != nil {
		return false, err
	}
	next, err := decide(current)
	if err != nil || unchanged(current, next) {
		return false, err
	}
	if current != nil {
		if _, err := c.run(ctx, c.program, "mcp", "remove", "-s", "user", Name); err != nil {
			return false, err
		}
	}
	if next != nil {
		// The JSON goes as an argument: claude refuses to read it from stdin
		// inside a Claude Code session.
		if _, err := c.run(ctx, c.program, "mcp", "add-json", "-s", "user", Name, string(encodeEntry(*next, stdioShape))); err != nil {
			return false, err
		}
	}
	return true, recorded(ctx, c, "Claude Code", next)
}

// Codex keeps its servers in config.toml; the codex command changes them and
// reports them as JSON.
type codexCLI struct {
	program string
	config  string
	run     func(ctx context.Context, program string, args ...string) ([]byte, error)
}

func codexStore(_ context.Context, system System) (store, error) {
	program, err := system.LookPath("codex")
	if err != nil {
		return nil, notSetUp{"Codex's codex command is not on PATH. Run this again where codex runs"}
	}
	home := system.Getenv("CODEX_HOME")
	if home == "" {
		home = filepath.Join(system.Home, ".codex")
	}
	return codexCLI{program: program, config: filepath.Join(home, "config.toml"), run: system.Run}, nil
}

func (c codexCLI) where() string { return c.config }

func (c codexCLI) read(ctx context.Context) (*entry, error) {
	output, err := c.run(ctx, c.program, "mcp", "list", "--json")
	if err != nil {
		return nil, err
	}
	var servers []struct {
		Name      string `json:"name"`
		Transport struct {
			Type    string            `json:"type"`
			Command string            `json:"command"`
			Args    []string          `json:"args"`
			Env     map[string]string `json:"env"`
			URL     string            `json:"url"`
		} `json:"transport"`
	}
	if err := json.Unmarshal(output, &servers); err != nil {
		return nil, fmt.Errorf("codex mcp list --json printed something OfficeRoutines cannot read: %v", err)
	}
	for _, server := range servers {
		if server.Name != Name {
			continue
		}
		transport := server.Transport
		if transport.URL != "" {
			return &entry{foreign: "a server at " + transport.URL}, nil
		}
		found := Server{Command: transport.Command, Args: transport.Args, Env: transport.Env}
		if transport.Type != "stdio" || !found.local() {
			return &entry{foreign: describe(found)}, nil
		}
		return &entry{server: found}, nil
	}
	return nil, nil
}

func (c codexCLI) update(ctx context.Context, decide func(*entry) (*Server, error)) (bool, error) {
	current, err := c.read(ctx)
	if err != nil {
		return false, err
	}
	next, err := decide(current)
	if err != nil || unchanged(current, next) {
		return false, err
	}
	if next == nil {
		if _, err := c.run(ctx, c.program, "mcp", "remove", Name); err != nil {
			return false, err
		}
	} else {
		// add replaces an entry with the same name, environment included.
		args := []string{"mcp", "add", Name}
		for _, key := range slices.Sorted(maps.Keys(next.Env)) {
			args = append(args, "--env", key+"="+next.Env[key])
		}
		args = append(append(args, "--", next.Command), next.Args...)
		if _, err := c.run(ctx, c.program, args...); err != nil {
			return false, err
		}
	}
	return true, recorded(ctx, c, "Codex", next)
}

// OpenClaw keeps its servers under mcp.servers in openclaw.json, which may
// hold JSON5; the openclaw command changes them and reports them as JSON.
type openClawCLI struct {
	program string
	config  string
	run     func(ctx context.Context, program string, args ...string) ([]byte, error)
}

func openClawStore(ctx context.Context, system System) (store, error) {
	program, err := system.LookPath("openclaw")
	if err != nil {
		return nil, notSetUp{"OpenClaw's openclaw command is not on PATH. Run this again where openclaw runs"}
	}
	config, err := printedPath(ctx, system, program, "config", "file")
	if err != nil {
		return nil, err
	}
	return openClawCLI{program: program, config: config, run: system.Run}, nil
}

func (c openClawCLI) where() string { return c.config }

func (c openClawCLI) read(ctx context.Context) (*entry, error) {
	output, err := c.run(ctx, c.program, "mcp", "list", "--json")
	if err != nil {
		return nil, err
	}
	var servers map[string]json.RawMessage
	if err := json.Unmarshal(output, &servers); err != nil {
		return nil, fmt.Errorf("openclaw mcp list --json printed something OfficeRoutines cannot read: %v", err)
	}
	if raw, ok := servers[Name]; ok {
		return decodeEntry(raw, commandShape), nil
	}
	return nil, nil
}

func (c openClawCLI) update(ctx context.Context, decide func(*entry) (*Server, error)) (bool, error) {
	current, err := c.read(ctx)
	if err != nil {
		return false, err
	}
	next, err := decide(current)
	if err != nil || unchanged(current, next) {
		return false, err
	}
	if next == nil {
		_, err = c.run(ctx, c.program, "mcp", "unset", Name)
	} else {
		// set replaces the whole entry, and unlike add it does not start the
		// server first.
		_, err = c.run(ctx, c.program, "mcp", "set", Name, string(encodeEntry(*next, commandShape)))
	}
	if err != nil {
		return false, err
	}
	return true, recorded(ctx, c, "OpenClaw", next)
}

// Hermes Agent keeps its servers under mcp_servers in config.yaml; the hermes
// command changes them and reports them as JSON. hermes mcp add would start
// the server and ask questions first, so the entry is set as one value.
type hermesCLI struct {
	program string
	config  string
	run     func(ctx context.Context, program string, args ...string) ([]byte, error)
}

// hermesKey is OfficeRoutines' entry in Hermes's config.
const hermesKey = "mcp_servers." + Name

func hermesStore(ctx context.Context, system System) (store, error) {
	program, err := system.LookPath("hermes")
	if err != nil {
		return nil, notSetUp{"Hermes Agent's hermes command is not on PATH. Run this again where hermes runs"}
	}
	config, err := printedPath(ctx, system, program, "config", "path")
	if err != nil {
		return nil, err
	}
	return hermesCLI{program: program, config: config, run: system.Run}, nil
}

func (c hermesCLI) where() string { return c.config }

func (c hermesCLI) read(ctx context.Context) (*entry, error) {
	raw, found, err := c.get(ctx)
	if !found || err != nil {
		return nil, err
	}
	return decodeEntry(raw, commandShape), nil
}

// get returns Hermes's JSON for OfficeRoutines' entry, and whether there is one.
func (c hermesCLI) get(ctx context.Context) (json.RawMessage, bool, error) {
	output, err := c.run(ctx, c.program, "config", "get", hermesKey, "--json")
	if err != nil {
		if strings.Contains(err.Error(), "Config key not set") {
			return nil, false, nil
		}
		return nil, false, err
	}
	return bytes.TrimSpace(output), true, nil
}

func (c hermesCLI) update(ctx context.Context, decide func(*entry) (*Server, error)) (bool, error) {
	current, err := c.read(ctx)
	if err != nil {
		return false, err
	}
	next, err := decide(current)
	if err != nil || unchanged(current, next) {
		return false, err
	}
	if next == nil {
		if _, err := c.run(ctx, c.program, "config", "unset", hermesKey); err != nil {
			return false, err
		}
		return true, recorded(ctx, c, "Hermes Agent", nil)
	}
	value := string(encodeEntry(*next, commandShape))
	if _, err := c.run(ctx, c.program, "config", "set", hermesKey, value); err != nil {
		return false, err
	}
	raw, found, err := c.get(ctx)
	if err != nil {
		return true, err
	}
	// Before 0.20.4, Hermes kept a JSON value as text, which it cannot start.
	if found && bytes.HasPrefix(raw, []byte(`"`)) {
		if _, err := c.run(ctx, c.program, "config", "unset", hermesKey); err != nil {
			return true, err
		}
		return true, fmt.Errorf("this Hermes Agent saved the server as text, which it cannot start, so OfficeRoutines removed it again. "+
			"Update Hermes Agent, then run this again. To add OfficeRoutines yourself, put this under mcp_servers in %s: %s: %s",
			c.config, Name, value)
	}
	var got *entry
	if found {
		got = decodeEntry(raw, commandShape)
	}
	return true, holds(got, next, "Hermes Agent", c.config)
}

// printedPath runs an app command that prints the path of its setup file.
func printedPath(ctx context.Context, system System, program string, args ...string) (string, error) {
	output, err := system.Run(ctx, program, args...)
	if err != nil {
		return "", err
	}
	lines := strings.Split(strings.TrimSpace(string(output)), "\n")
	path := strings.TrimSpace(lines[len(lines)-1])
	if !filepath.IsAbs(path) {
		return "", fmt.Errorf("%s %s printed %q, not the path of its setup file", filepath.Base(program), strings.Join(args, " "), path)
	}
	return path, nil
}

func unchanged(current *entry, next *Server) bool {
	if next == nil {
		return current == nil
	}
	return current != nil && current.foreign == "" && current.server.same(*next)
}

// recorded checks that the app now holds what its command was asked for.
func recorded(ctx context.Context, s store, app string, want *Server) error {
	got, err := s.read(ctx)
	if err != nil {
		return err
	}
	return holds(got, want, app, s.where())
}

func holds(got *entry, want *Server, app, config string) error {
	if !unchanged(got, want) {
		return fmt.Errorf("%s's command succeeded, but %s does not hold the change", app, config)
	}
	return nil
}
