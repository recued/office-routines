package officecli

import (
	"context"
	"fmt"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"unicode/utf16"

	"golang.org/x/sys/windows"
)

// Protect both the cmd /c invocation and the forwarding batch file's %* line.
var batchArgumentEscaper = strings.NewReplacer(
	"^", "^^^^", "\"", "^^^\"", "&", "^^^&", "|", "^^^|",
	"<", "^^^<", ">", "^^^>", "(", "^^^(", ")", "^^^)", "!", "^^^!",
)

func backendCommand(ctx context.Context, path string, args ...string) (*exec.Cmd, error) {
	switch strings.ToLower(filepath.Ext(path)) {
	case ".bat", ".cmd":
		return batchCommand(ctx, path, args)
	default:
		return exec.CommandContext(ctx, path, args...), nil
	}
}

func batchCommand(ctx context.Context, path string, args []string) (*exec.Cmd, error) {
	systemDir, err := windows.GetSystemDirectory()
	if err != nil {
		return nil, fmt.Errorf("find Windows Command Prompt: %w", err)
	}
	var line strings.Builder
	line.WriteString(`"` + path + `"`)
	for _, arg := range args {
		if strings.ContainsAny(arg, "\r\n") {
			return nil, fmt.Errorf("Windows batch launchers require single-line arguments. Set OFRT_OFFICECLI to officecli.exe")
		}
		line.WriteByte(' ')
		line.WriteString(batchArgumentEscaper.Replace(windows.EscapeArg(arg)))
	}
	const maxBatchLine = 8191
	if len(utf16.Encode([]rune(line.String()))) > maxBatchLine {
		return nil, fmt.Errorf("Windows batch command exceeds the Command Prompt length limit. Set OFRT_OFFICECLI to officecli.exe")
	}
	// Expand the composed line once so literal percent signs in the path and
	// arguments survive. Disable AutoRun and delayed variable expansion.
	const lineVariable = "OFRT_OFFICECLI_BATCH_LINE"
	command := exec.CommandContext(ctx, filepath.Join(systemDir, "cmd.exe"))
	command.SysProcAttr = &syscall.SysProcAttr{
		CmdLine: `cmd.exe /d /e:on /s /v:off /c "%` + lineVariable + `%"`,
	}
	command.Env = append(command.Environ(), lineVariable+"="+line.String())
	return command, nil
}
