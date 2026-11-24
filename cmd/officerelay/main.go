package main

import (
	"context"
	"encoding/json"
	"flag"
	"fmt"
	"os"
	"os/signal"

	"officerelay/internal/jobs"
	"officerelay/internal/officecli"
)

func main() {
	if len(os.Args) > 1 && os.Args[1] == "job" {
		os.Exit(runJob(os.Args[2:]))
	}
	path, err := officecli.Resolve()
	if err != nil {
		fmt.Fprintln(os.Stderr, "officerelay:", err)
		os.Exit(1)
	}
	code, err := officecli.Passthrough(path, os.Args[1:])
	if err != nil {
		fmt.Fprintln(os.Stderr, "officerelay:", err)
	}
	os.Exit(code)
}

func runJob(args []string) int {
	usage := "Usage: officerelay job run [--inputs directory] [--output path] job.json"
	if len(args) == 0 || args[0] == "--help" || args[0] == "-h" {
		fmt.Fprintln(os.Stdout, usage)
		return 0
	}
	if args[0] != "run" {
		fmt.Fprintln(os.Stderr, usage)
		return 2
	}
	flags := flag.NewFlagSet("officerelay job run", flag.ContinueOnError)
	flags.Usage = func() { fmt.Fprintln(flags.Output(), usage) }
	inputs := flags.String("inputs", "", "directory for relative input paths")
	output := flags.String("output", "", "path for the new file or results directory")
	if err := flags.Parse(args[1:]); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() != 1 {
		flags.Usage()
		return 2
	}
	path, err := officecli.Resolve()
	if err != nil {
		fmt.Fprintln(os.Stderr, "officerelay:", err)
		return 1
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt)
	defer stop()
	receipt, err := jobs.Run(ctx, flags.Arg(0), *inputs, *output, &officecli.Client{Path: path})
	if err != nil {
		fmt.Fprintln(os.Stderr, "officerelay:", err)
		return 1
	}
	if err := json.NewEncoder(os.Stdout).Encode(receipt); err != nil {
		fmt.Fprintln(os.Stderr, "officerelay:", err)
		return 1
	}
	return 0
}
