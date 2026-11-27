package liveexcel

import (
	"context"
	"errors"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"syscall"
	"time"

	"golang.org/x/sys/windows"
)

const desktopFocusEvent = `Local\OfficeRoutines.Desktop.Focus`

// DesktopLauncher opens the installed desktop window within the Office user's session.
func DesktopLauncher(path string) func(context.Context) error {
	if !filepath.IsAbs(path) || !strings.EqualFold(filepath.Base(path), "office-desktop.ps1") {
		return nil
	}
	if info, err := os.Stat(path); err != nil || !info.Mode().IsRegular() {
		return nil
	}
	return func(ctx context.Context) error {
		if found, err := focusDesktop(); found || err != nil {
			return err
		}
		system, err := windows.GetSystemDirectory()
		if err != nil {
			return err
		}
		powershell := filepath.Join(system, "WindowsPowerShell", "v1.0", "powershell.exe")
		command := exec.Command(powershell, "-NoProfile", "-STA", "-WindowStyle", "Hidden",
			"-ExecutionPolicy", "RemoteSigned", "-File", path)
		command.SysProcAttr = &syscall.SysProcAttr{HideWindow: true}
		if err := command.Start(); err != nil {
			return fmt.Errorf("could not start OfficeRoutines: %w", err)
		}
		exited := make(chan error, 1)
		go func() { exited <- command.Wait() }()
		ticker := time.NewTicker(100 * time.Millisecond)
		defer ticker.Stop()
		for {
			select {
			case err := <-exited:
				if found, focusErr := focusDesktop(); found || focusErr != nil {
					return focusErr
				}
				if err != nil {
					return fmt.Errorf("the OfficeRoutines window could not start: %w", err)
				}
				return fmt.Errorf("the OfficeRoutines window closed before it was ready")
			case <-ticker.C:
				if found, err := focusDesktop(); found || err != nil {
					return err
				}
			case <-ctx.Done():
				return fmt.Errorf("the OfficeRoutines window did not become ready: %w", ctx.Err())
			}
		}
	}
}

func focusDesktop() (bool, error) {
	name := windows.StringToUTF16Ptr(desktopFocusEvent)
	event, err := windows.OpenEvent(windows.EVENT_MODIFY_STATE, false, name)
	if errors.Is(err, windows.ERROR_FILE_NOT_FOUND) {
		return false, nil
	}
	if err != nil {
		return false, err
	}
	defer windows.CloseHandle(event)
	return true, windows.SetEvent(event)
}
