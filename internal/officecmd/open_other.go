//go:build !darwin && !windows

package officecmd

// DefaultOpener is nil where desktop Office does not run.
var DefaultOpener Opener
