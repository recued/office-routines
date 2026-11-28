package agentsetup

import (
	"bytes"
	"context"
	_ "embed"
	"encoding/json"
	"errors"
	"fmt"
	"maps"
	"os"
	"path/filepath"
	"slices"
	"strings"
)

// DSH (DeepSeek Harness) gains capabilities from bundles: packages whose
// cordis.patch.yml adds plugin rows to a profile. OfficeRoutines writes a
// bundle with one row, DSH's own MCP client set to start this ofrt, and
// installs its folder in DSH's web profile with dsh plugin. DSH links a local
// folder instead of copying it, so the folder stays where OfficeRoutines
// writes it, and writing it again changes what DSH loads.
const (
	dshPackage = "@local/officeroutines"
	dshProfile = "web"
	// dshVersions names the DSH releases the bundle is tested with. DSH
	// refuses to install it on others.
	dshVersions = "^0.2.2-rc.5"
)

//go:embed dsh-icon.svg
var dshIcon []byte

type dshCLI struct {
	program  string
	lookPath func(string) (string, error)
	run      func(ctx context.Context, program string, args ...string) ([]byte, error)
	// profile is the web profile's folder, and folder the bundle's.
	profile string
	folder  string
}

func dshStore(_ context.Context, system System) (store, error) {
	program, err := system.LookPath("dsh")
	if err != nil {
		return nil, notSetUp{"DSH's dsh command is not on PATH. Install it with npm install -g @deepseek-ai/dsh, then run this again"}
	}
	home := system.Getenv("DSH_HOME")
	if !filepath.IsAbs(home) {
		home = filepath.Join(system.Home, ".dsh")
	}
	return dshCLI{
		program: program, lookPath: system.LookPath, run: system.Run,
		profile: filepath.Join(home, "profiles", dshProfile),
		folder:  filepath.Join(system.ConfigDir, "OfficeRoutines", "dsh", "officeroutines"),
	}, nil
}

func (d dshCLI) where() string { return filepath.Join(d.folder, "cordis.patch.yml") }

// read reports the bundle when the web profile installs it.
func (d dshCLI) read(context.Context) (*entry, error) {
	path := filepath.Join(d.profile, "package.json")
	data, err := os.ReadFile(path)
	if errors.Is(err, os.ErrNotExist) {
		return nil, nil
	}
	if err != nil {
		return nil, err
	}
	var manifest struct {
		Dependencies map[string]string `json:"dependencies"`
	}
	if err := json.Unmarshal(data, &manifest); err != nil {
		return nil, fmt.Errorf("%s is not JSON OfficeRoutines can read: %v", path, err)
	}
	spec, ok := manifest.Dependencies[dshPackage]
	if !ok {
		return nil, nil
	}
	if !d.installs(spec) {
		return &entry{foreign: "it installs " + dshPackage + " from " + spec}, nil
	}
	// The folder holds this server only while every file is what an install
	// writes for it. A missing, edited, or older file is a stale folder, which
	// another install repairs.
	var server Server
	data, err = os.ReadFile(filepath.Join(d.folder, "server.json"))
	if err != nil || json.Unmarshal(data, &server) != nil {
		return &entry{}, nil
	}
	contents, err := dshBundleContents(server)
	if err != nil {
		return nil, err
	}
	for _, name := range dshBundleFiles {
		if data, err := os.ReadFile(filepath.Join(d.folder, filepath.FromSlash(name))); err != nil || !bytes.Equal(data, contents[name]) {
			return &entry{}, nil
		}
	}
	return &entry{server: server}, nil
}

// installs reports whether a profile dependency spec names the bundle's
// folder. pnpm may record it relative to the profile.
func (d dshCLI) installs(spec string) bool {
	path, ok := strings.CutPrefix(spec, "link:")
	if !ok {
		if path, ok = strings.CutPrefix(spec, "file:"); !ok {
			return false
		}
	}
	if !filepath.IsAbs(path) {
		path = filepath.Join(d.profile, path)
	}
	return samePath(path, d.folder)
}

func samePath(a, b string) bool {
	if resolved, err := filepath.EvalSymlinks(a); err == nil {
		a = resolved
	}
	if resolved, err := filepath.EvalSymlinks(b); err == nil {
		b = resolved
	}
	return filepath.Clean(a) == filepath.Clean(b)
}

func (d dshCLI) update(ctx context.Context, decide func(*entry) (*Server, error)) (bool, error) {
	current, err := d.read(ctx)
	if err != nil {
		return false, err
	}
	next, err := decide(current)
	if err != nil || unchanged(current, next) {
		return false, err
	}
	if next == nil {
		if err := d.plugin(ctx, "remove", dshPackage); err != nil {
			return false, err
		}
		if err := removeDSHBundle(d.folder); err != nil {
			return true, err
		}
		return true, recorded(ctx, d, "DSH", nil)
	}
	if err := writeDSHBundle(d.folder, *next); err != nil {
		return false, err
	}
	if current == nil {
		if err := d.plugin(ctx, "add", d.folder); err != nil {
			return false, err
		}
	}
	return true, recorded(ctx, d, "DSH", next)
}

// plugin runs dsh plugin, which hands the command to pnpm in the profile.
func (d dshCLI) plugin(ctx context.Context, args ...string) error {
	if _, err := d.lookPath("pnpm"); err != nil {
		return errors.New("DSH installs plugins with pnpm, which is not on PATH. Install pnpm, then run this again")
	}
	_, err := d.run(ctx, d.program, append([]string{"plugin", "--profile", dshProfile}, args...)...)
	return err
}

// dshBundleFiles are the files OfficeRoutines writes into the bundle folder,
// server.json last.
var dshBundleFiles = []string{"package.json", "cordis.patch.yml", "icon.svg", "locale/en.json", "locale/zh.json", "server.json"}

func writeDSHBundle(folder string, server Server) error {
	contents, err := dshBundleContents(server)
	if err != nil {
		return err
	}
	if err := os.MkdirAll(filepath.Join(folder, "locale"), 0o755); err != nil {
		return err
	}
	for _, name := range dshBundleFiles {
		if err := writeAtomic(filepath.Join(folder, filepath.FromSlash(name)), contents[name]); err != nil {
			return err
		}
	}
	return nil
}

// dshBundleContents is every file of the bundle that starts server.
func dshBundleContents(server Server) (map[string][]byte, error) {
	manifest, err := marshal(map[string]any{
		"name":        dshPackage,
		"version":     "1.0.0",
		"private":     true,
		"description": "Connects OfficeRoutines, so the agent can work with Excel, Word, and PowerPoint documents.",
		"type":        "module",
		"exports":     map[string]string{"./locale/*.json": "./locale/*.json", "./icon": "./icon.svg"},
		"files":       []string{"cordis.patch.yml", "locale/*.json", "icon.svg", "server.json"},
		"engines":     map[string]string{"dsh": dshVersions},
		"dsh":         map[string]any{"bundle": map[string]string{"patch": "./cordis.patch.yml"}},
	})
	if err != nil {
		return nil, err
	}
	english, err := marshal(map[string]any{"meta": map[string]string{
		"title": "OfficeRoutines",
		"description": "Lets the agent read and change Excel, Word, and PowerPoint files through OfficeRoutines on this computer, " +
			"and documents open in Office when the OfficeRoutines companion was running at setup. Its tools are named " +
			"mcp__officeroutines__…. Unless it was set up with --allow-folder, the agent can open any file your account can. " +
			"ofrt job mcp install dsh wrote this plugin: run it again after you move ofrt or start the companion, and run " +
			"ofrt job mcp uninstall dsh to remove it.",
	}})
	if err != nil {
		return nil, err
	}
	chinese, err := marshal(map[string]any{"meta": map[string]string{
		"title": "OfficeRoutines",
		"description": "让智能体通过本机的 OfficeRoutines 读取和修改 Excel、Word 和 PowerPoint 文件；" +
			"如果设置时 OfficeRoutines 配套程序正在运行，还能修改在 Office 中打开的文档。工具名称以 mcp__officeroutines__ 开头。" +
			"除非设置时使用了 --allow-folder，否则智能体可以打开当前账户能访问的任何文件。" +
			"此插件由 ofrt job mcp install dsh 生成：移动 ofrt 或启动配套程序后请重新运行该命令；运行 ofrt job mcp uninstall dsh 可将其移除。",
	}})
	if err != nil {
		return nil, err
	}
	record, err := marshal(server)
	if err != nil {
		return nil, err
	}
	return map[string][]byte{
		"package.json": append(manifest, '\n'), "cordis.patch.yml": dshPatch(server), "icon.svg": dshIcon,
		"locale/en.json": append(english, '\n'), "locale/zh.json": append(chinese, '\n'), "server.json": append(record, '\n'),
	}, nil
}

// dshPatch adds DSH's MCP client set to start server. Strings are written as
// JSON strings, which YAML reads as double-quoted scalars.
func dshPatch(server Server) []byte {
	quote := func(s string) string {
		data, err := marshal(s)
		if err != nil {
			panic(err) // strings only
		}
		return string(data)
	}
	var b bytes.Buffer
	b.WriteString("# Written by ofrt job mcp install dsh. Run it again after you move ofrt.\n")
	b.WriteString("- insert:\n")
	b.WriteString("    - id: " + Name + "\n")
	b.WriteString("      name: '@deepseek-ai/dsh-mcp-client'\n")
	b.WriteString("      config:\n")
	b.WriteString("        serverName: " + Name + "\n")
	b.WriteString("        transport: stdio\n")
	b.WriteString("        command: " + quote(server.Command) + "\n")
	b.WriteString("        args:\n")
	for _, arg := range server.Args {
		b.WriteString("          - " + quote(arg) + "\n")
	}
	if len(server.Env) > 0 {
		b.WriteString("        env:\n")
		for _, key := range slices.Sorted(maps.Keys(server.Env)) {
			b.WriteString("          " + quote(key) + ": " + quote(server.Env[key]) + "\n")
		}
	}
	b.WriteString("        failOnStartupError: true\n")
	return b.Bytes()
}

func removeDSHBundle(folder string) error {
	for _, name := range dshBundleFiles {
		if err := os.Remove(filepath.Join(folder, filepath.FromSlash(name))); err != nil && !errors.Is(err, os.ErrNotExist) {
			return err
		}
	}
	for _, dir := range []string{filepath.Join(folder, "locale"), folder} {
		if err := os.Remove(dir); err != nil && !errors.Is(err, os.ErrNotExist) {
			return fmt.Errorf("removed OfficeRoutines' files from %s, which still holds others: %w", dir, err)
		}
	}
	os.Remove(filepath.Dir(folder)) // the dsh folder, when nothing else is in it
	return nil
}

// writeAtomic replaces path with data, so DSH never reads half a file.
func writeAtomic(path string, data []byte) error {
	temp, err := os.CreateTemp(filepath.Dir(path), "."+filepath.Base(path)+".*")
	if err != nil {
		return err
	}
	defer os.Remove(temp.Name())
	if _, err := temp.Write(data); err != nil {
		temp.Close()
		return err
	}
	if err := temp.Chmod(0o644); err != nil {
		temp.Close()
		return err
	}
	if err := temp.Sync(); err != nil {
		temp.Close()
		return err
	}
	if err := temp.Close(); err != nil {
		return err
	}
	return os.Rename(temp.Name(), path)
}
