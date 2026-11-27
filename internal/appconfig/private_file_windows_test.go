package appconfig

import (
	"testing"

	"golang.org/x/sys/windows"
)

func TestPrivateWindowsDescriptorRejectsSharedAccess(t *testing.T) {
	user, err := windows.GetCurrentProcessToken().GetTokenUser()
	if err != nil {
		t.Fatal(err)
	}
	sid := user.User.Sid.String()
	for _, test := range []struct {
		name, dacl string
		private    bool
	}{
		{"private", "D:P(A;;FA;;;" + sid + ")(A;;FA;;;SY)", true},
		{"shared", "D:P(A;;FA;;;" + sid + ")(A;;FR;;;WD)", false},
	} {
		t.Run(test.name, func(t *testing.T) {
			descriptor, err := windows.SecurityDescriptorFromString("O:" + sid + test.dacl)
			if err != nil {
				t.Fatal(err)
			}
			if err := validatePrivate(descriptor); (err == nil) != test.private {
				t.Fatalf("private descriptor check: %v", err)
			}
		})
	}
}
