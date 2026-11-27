package appconfig

import (
	"errors"
	"os"
	"unsafe"

	"golang.org/x/sys/windows"
)

const privateSecurity = windows.OWNER_SECURITY_INFORMATION | windows.DACL_SECURITY_INFORMATION

func checkPrivate(file *os.File, _ os.FileInfo) error {
	raw, err := file.SyscallConn()
	if err != nil {
		return err
	}
	var descriptor *windows.SECURITY_DESCRIPTOR
	var descriptorError error
	err = raw.Control(func(handle uintptr) {
		descriptor, descriptorError = windows.GetSecurityInfo(windows.Handle(handle), windows.SE_FILE_OBJECT, privateSecurity)
	})
	if err != nil {
		return err
	}
	if descriptorError != nil {
		return descriptorError
	}
	return validatePrivate(descriptor)
}

func checkPrivateDirectory(path string, _ os.FileInfo) error {
	descriptor, err := windows.GetNamedSecurityInfo(path, windows.SE_FILE_OBJECT, privateSecurity)
	if err != nil {
		return err
	}
	return validatePrivate(descriptor)
}

func validatePrivate(descriptor *windows.SECURITY_DESCRIPTOR) error {
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		return err
	}
	trusted := func(sid *windows.SID) bool {
		return sid != nil && (sid.Equals(user.User.Sid) || sid.IsWellKnown(windows.WinLocalSystemSid) ||
			sid.IsWellKnown(windows.WinBuiltinAdministratorsSid))
	}
	owner, _, err := descriptor.Owner()
	if err != nil || !trusted(owner) {
		return errors.New("the Windows file owner must be the current user, SYSTEM, or administrators")
	}
	dacl, _, err := descriptor.DACL()
	if err != nil || dacl == nil {
		return errors.New("the Windows access control list is missing")
	}
	for i := uint32(0); i < uint32(dacl.AceCount); i++ {
		var ace *windows.ACCESS_ALLOWED_ACE
		if err := windows.GetAce(dacl, i, &ace); err != nil {
			return err
		}
		if ace.Header.AceType == windows.ACCESS_DENIED_ACE_TYPE {
			continue
		}
		if ace.Header.AceType != windows.ACCESS_ALLOWED_ACE_TYPE ||
			!trusted((*windows.SID)(unsafe.Pointer(&ace.SidStart))) {
			return errors.New("the Windows access control list grants access beyond the current user, SYSTEM, or administrators")
		}
	}
	return nil
}

func protectPrivate(path string, directory bool) error {
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		return err
	}
	flags := ""
	if directory {
		flags = "OICI"
	}
	descriptor, err := windows.SecurityDescriptorFromString("D:P(A;" + flags + ";FA;;;" + user.User.Sid.String() + ")")
	if err != nil {
		return err
	}
	dacl, _, err := descriptor.DACL()
	if err != nil {
		return err
	}
	return windows.SetNamedSecurityInfo(path, windows.SE_FILE_OBJECT,
		windows.DACL_SECURITY_INFORMATION|windows.PROTECTED_DACL_SECURITY_INFORMATION, nil, nil, dacl, nil)
}
