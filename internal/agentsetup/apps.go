package agentsetup

import (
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

func claudeDesktopStore(system System) (store, error) {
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

func cursorStore(system System) (store, error) {
	return configFile("Cursor", filepath.Join(system.Home, ".cursor", "mcp.json"), "mcpServers", commandShape)
}

// vsCodeStore uses the user profile's mcp.json, where `code --add-mcp` adds
// servers.
func vsCodeStore(system System) (store, error) {
	return configFile("VS Code", filepath.Join(system.ConfigDir, "Code", "User", "mcp.json"), "servers", commandShape)
}

// lmStudioStore finds LM Studio's home the way LM Studio does: the folder
// named in ~/.lmstudio-home-pointer, else ~/.cache/lm-studio when it exists,
// else ~/.lmstudio.
func lmStudioStore(system System) (store, error) {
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
func openCodeStore(system System) (store, error) {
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

func claudeCodeStore(system System) (store, error) {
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

func codexStore(system System) (store, error) {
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
	if !unchanged(got, want) {
		return fmt.Errorf("%s's command succeeded, but %s does not hold the change", app, s.where())
	}
	return nil
}
