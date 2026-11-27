// Package filescope limits the saved files a remote job may select.
package filescope

import (
	"context"
	"fmt"
	"os"
	"path/filepath"
)

type Scope struct {
	folders []string
}

// New confines access to the resolved folders. An empty list allows live
// jobs but prevents saved-file reads and writes.
func New(folders []string) (*Scope, error) {
	scope := &Scope{}
	for _, folder := range folders {
		path, err := canonical(folder)
		if err != nil {
			return nil, err
		}
		info, err := os.Stat(path)
		if err != nil || !info.IsDir() {
			return nil, fmt.Errorf("%q must be an existing directory", folder)
		}
		scope.folders = append(scope.folders, path)
	}
	return scope, nil
}

type scopeKey struct{}

func (scope *Scope) Context(ctx context.Context) context.Context {
	if scope == nil {
		return ctx
	}
	return context.WithValue(ctx, scopeKey{}, scope)
}

// Source resolves the input and checks its actual location. Filesystem
// callers use the returned path, including when the input was a symlink.
func Source(ctx context.Context, path string) (string, error) {
	scope, ok := ctx.Value(scopeKey{}).(*Scope)
	if !ok || path == "" {
		return path, nil
	}
	return scope.resolve(path)
}

// Destination checks the existing parent of a new output file or directory.
// Existing output checks and atomic publication belong to the job.
func Destination(ctx context.Context, path string) (string, error) {
	scope, ok := ctx.Value(scopeKey{}).(*Scope)
	if !ok || path == "" {
		return path, nil
	}
	absolute, err := filepath.Abs(path)
	if err != nil {
		return "", err
	}
	parent, err := scope.resolve(filepath.Dir(absolute))
	if err != nil {
		return "", err
	}
	return filepath.Join(parent, filepath.Base(absolute)), nil
}

func (scope *Scope) resolve(path string) (string, error) {
	if len(scope.folders) == 0 {
		return "", fmt.Errorf("saved-file access requires --allow-folder on the MCP listener")
	}
	resolved, err := canonical(path)
	if err != nil {
		return "", err
	}
	for _, folder := range scope.folders {
		relative, err := filepath.Rel(folder, resolved)
		if err == nil && filepath.IsLocal(relative) {
			return resolved, nil
		}
	}
	return "", fmt.Errorf("%q is outside the MCP allowed folders", path)
}

func canonical(path string) (string, error) {
	absolute, err := filepath.Abs(path)
	if err != nil {
		return "", err
	}
	return filepath.EvalSymlinks(absolute)
}
