package main

import (
	"context"
	"flag"
	"fmt"
	"os"
	"os/exec"
	"strings"
	"time"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecli"
)

var releaseVersion = "dev"
var releaseSource = ""

type buildInfo struct {
	Version string `json:"version"`
	Source  string `json:"source_sha256,omitempty"`
}

type diagnostic struct {
	OfficeRoutines buildInfo `json:"officeroutines"`
	OfficeCLI      string    `json:"officecli_path,omitempty"`
	Backend        string    `json:"officecli_version,omitempty"`
	Tested         string    `json:"officecli_tested,omitempty"`
	Connection     string    `json:"connection_file,omitempty"`
	Companion      string    `json:"companion,omitempty"`
	Errors         []string  `json:"errors,omitempty"`
	Warnings       []string  `json:"warnings,omitempty"`
}

func runLocalControl(action string, args []string) int {
	if action == "version" {
		if len(args) != 0 {
			fmt.Fprintln(os.Stderr, "Usage: ofrt job version")
			return 2
		}
		return recipeResult(buildInfo{Version: releaseVersion, Source: releaseSource}, nil)
	}
	flags := flag.NewFlagSet("ofrt job "+action, flag.ContinueOnError)
	connection := flags.String("excel", appconfig.Env("EXCEL_CONNECTION"), "private companion connection file")
	var officeCLIPath bool
	if action == "doctor" {
		flags.BoolVar(&officeCLIPath, "officecli-path", false, "print the resolved OfficeCLI executable path")
	}
	if err := flags.Parse(args); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() != 0 {
		flags.Usage()
		return 2
	}
	if officeCLIPath {
		path, err := officecli.Resolve()
		if err == nil {
			_, err = fmt.Fprintln(os.Stdout, path)
		}
		return recipeResult(nil, err)
	}
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	defer cancel()
	if action == "doctor" {
		return recipeResult(diagnose(ctx, *connection), nil)
	}
	if *connection == "" {
		return recipeResult(nil, fmt.Errorf("choose the owner's private companion connection file with --excel"))
	}
	client := liveexcel.NewClient(*connection)
	defer client.Close()
	var code string
	var err error
	if action == "forget-excel" {
		code, err = client.ForgetExcel(ctx)
	} else {
		code, err = client.PairingCode(ctx)
	}
	if err != nil {
		return recipeResult(nil, err)
	}
	fmt.Fprintln(os.Stdout, code)
	return 0
}

func diagnose(ctx context.Context, connection string) diagnostic {
	result := diagnostic{OfficeRoutines: buildInfo{Version: releaseVersion, Source: releaseSource}, Connection: connection}
	path, err := officecli.Resolve()
	if err == nil {
		result.OfficeCLI = path
		var output []byte
		output, err = exec.CommandContext(ctx, path, "--version").Output()
		result.Backend = strings.TrimSpace(string(output))
		if err == nil {
			// OfficeRoutines depends on how OfficeCLI behaves, so say when this
			// release is not one it is tested with.
			result.Tested = officecli.TestedRange()
			if warning := officecli.VersionWarning(result.Backend); warning != "" {
				result.Warnings = append(result.Warnings, warning)
			}
		}
	}
	if err != nil {
		result.Errors = append(result.Errors, "OfficeCLI: "+err.Error())
	}
	if connection != "" {
		client := liveexcel.NewClient(connection)
		defer client.Close()
		result.Companion = "running"
		if _, err := client.PairingCode(ctx); err != nil {
			result.Companion = "unavailable"
			result.Errors = append(result.Errors, err.Error())
		}
	}
	return result
}
