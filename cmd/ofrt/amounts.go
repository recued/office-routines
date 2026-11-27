package main

import (
	"context"
	"encoding/json"
	"fmt"
	"os"
	"os/signal"

	"officeroutines/internal/jobs"
)

func runAmounts(args []string) int {
	const usage = "Usage: ofrt job amounts inspect workbook.xlsx | preview job.json | copy output-directory preview-digest job.json"
	if len(args) == 0 || args[0] == "--help" || args[0] == "-h" {
		fmt.Fprintln(os.Stdout, usage)
		return 0
	}
	if (args[0] == "copy" && len(args) != 4) || (args[0] != "copy" && len(args) != 2) {
		fmt.Fprintln(os.Stderr, usage)
		return 2
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt)
	defer stop()
	var result any
	var err error
	switch args[0] {
	case "inspect":
		result, err = jobs.InspectAmountWorkbook(args[1])
	case "preview":
		result, err = jobs.PreviewAmountJob(ctx, args[1], "")
	case "copy":
		result, err = jobs.CopyAmountJob(ctx, args[3], args[1], args[2])
	default:
		fmt.Fprintln(os.Stderr, usage)
		return 2
	}
	if err == nil {
		err = json.NewEncoder(os.Stdout).Encode(result)
	}
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	return 0
}
