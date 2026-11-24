//go:build !darwin && !linux && !windows

package publish

import "errors"

func MoveNew(source, target string) error {
	return errors.New("publishing a verified result set requires an exclusive rename on this platform")
}
