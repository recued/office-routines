package staging

import (
	"fmt"
	"os"

	"golang.org/x/sys/windows"
)

func openLockedOfficeFile(path string) (*os.File, error) {
	name, err := windows.UTF16PtrFromString(path)
	if err != nil {
		return nil, err
	}
	handle, err := windows.CreateFile(name, windows.GENERIC_READ|windows.GENERIC_WRITE,
		windows.FILE_SHARE_READ|windows.FILE_SHARE_WRITE|windows.FILE_SHARE_DELETE,
		nil, windows.OPEN_EXISTING, windows.FILE_ATTRIBUTE_NORMAL, 0)
	if err != nil {
		return nil, err
	}
	if err := windows.LockFileEx(handle, windows.LOCKFILE_EXCLUSIVE_LOCK|windows.LOCKFILE_FAIL_IMMEDIATELY,
		0, ^uint32(0), ^uint32(0), new(windows.Overlapped)); err != nil {
		windows.CloseHandle(handle)
		return nil, fmt.Errorf("lock Office file for editing: %w", err)
	}
	return os.NewFile(uintptr(handle), path), nil
}

func preserveReplacementAccess(source *os.File, replacement string) error {
	const security = windows.OWNER_SECURITY_INFORMATION | windows.DACL_SECURITY_INFORMATION
	descriptor, err := windows.GetSecurityInfo(windows.Handle(source.Fd()), windows.SE_FILE_OBJECT, security)
	if err != nil {
		return err
	}
	owner, _, err := descriptor.Owner()
	if err != nil {
		return err
	}
	dacl, _, err := descriptor.DACL()
	if err != nil {
		return err
	}
	// Moving the copy on the same volume carries its ACL. Copy the original
	// grants so the private working directory's ACL does not become the new file's.
	return windows.SetNamedSecurityInfo(replacement, windows.SE_FILE_OBJECT,
		security|windows.PROTECTED_DACL_SECURITY_INFORMATION, owner, nil, dacl, nil)
}
