package officecli

import (
	"fmt"
	"os"
	"os/exec"
	"os/signal"
	"runtime"
	"unsafe"

	"golang.org/x/sys/windows"
)

func runPassthrough(command *exec.Cmd) error {
	job, err := windows.CreateJobObject(nil, nil)
	if err != nil {
		return fmt.Errorf("create OfficeCLI process job: %w", err)
	}
	defer windows.CloseHandle(job)

	if err := setJobLimits(job, windows.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE); err != nil {
		return fmt.Errorf("set OfficeCLI process job limits: %w", err)
	}

	// Enroll the wrapper before launch so the backend and its children inherit
	// the job. The wrapper holds its only handle, which closes on termination.
	if err := windows.AssignProcessToJobObject(job, windows.CurrentProcess()); err != nil {
		return fmt.Errorf("attach OfficeRoutines to the OfficeCLI process job: %w", err)
	}

	// OfficeCLI shares the console and receives Ctrl+C and Ctrl+Break itself.
	// Keep the wrapper alive until OfficeCLI can return its own exit status.
	interrupted := make(chan os.Signal, 1)
	signal.Notify(interrupted, os.Interrupt)
	defer signal.Stop(interrupted)

	runErr := command.Run()
	// A completed OfficeCLI command can leave a resident process behind.
	// Release the lifetime limit before closing the job on this path.
	if err := setJobLimits(job, 0); err != nil {
		// The job still includes this process, so report the failure before
		// closing the last handle terminates the job.
		fmt.Fprintln(os.Stderr, "ofrt: release OfficeCLI process job:", err)
		return err
	}
	return runErr
}

func setJobLimits(job windows.Handle, flags uint32) error {
	var limits windows.JOBOBJECT_EXTENDED_LIMIT_INFORMATION
	limits.BasicLimitInformation.LimitFlags = flags
	// The Windows binding passes the buffer address as a uintptr.
	var pin runtime.Pinner
	pin.Pin(&limits)
	defer pin.Unpin()
	_, err := windows.SetInformationJobObject(job, windows.JobObjectExtendedLimitInformation,
		uintptr(unsafe.Pointer(&limits)), uint32(unsafe.Sizeof(limits)))
	return err
}
