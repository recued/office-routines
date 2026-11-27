//go:build !darwin && !linux && !freebsd && !openbsd && !netbsd && !dragonfly

package recipes

import (
	"fmt"
	"os"
)

func lockWorkbook(_ *os.File) error {
	return fmt.Errorf("in-place recipe replay requires an exclusive workbook lock on this platform")
}
