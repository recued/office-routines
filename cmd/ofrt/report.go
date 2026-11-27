package main

import (
	"context"
	"encoding/json"
	"flag"
	"fmt"
	"os"
	"os/signal"

	"officeroutines/internal/jobs"
)

func runReport(args []string) int {
	const usage = `Usage: ofrt job report inspect --inputs path --workbook workbook.xlsx [--input-sheet name | --input-table name]
       ofrt job report preview [--inputs path] [--report workbook.xlsx] job.json`
	if len(args) == 0 || args[0] == "--help" || args[0] == "-h" {
		fmt.Fprintln(os.Stdout, usage)
		return 0
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt)
	defer stop()
	var result any
	var err error
	switch args[0] {
	case "inspect":
		flags := flag.NewFlagSet("ofrt job report inspect", flag.ContinueOnError)
		flags.Usage = func() { fmt.Fprintln(flags.Output(), usage) }
		inputs := flags.String("inputs", "", "CSV export folder or XLSX source")
		workbook := flags.String("workbook", "", "saved XLSX report or template")
		sheet := flags.String("input-sheet", "", "worksheet to inspect in the XLSX source")
		table := flags.String("input-table", "", "named table to inspect in the XLSX source")
		if err := flags.Parse(args[1:]); err != nil {
			if err == flag.ErrHelp {
				return 0
			}
			return 2
		}
		if *inputs == "" || *workbook == "" || flags.NArg() != 0 {
			flags.Usage()
			return 2
		}
		result, err = jobs.InspectTableReport(ctx, *inputs, *workbook, jobs.ReportWorkbookInput{Sheet: *sheet, Table: *table})
	case "preview":
		flags := flag.NewFlagSet("ofrt job report preview", flag.ContinueOnError)
		flags.Usage = func() { fmt.Fprintln(flags.Output(), usage) }
		inputs := flags.String("inputs", "", "replacement CSV export folder or XLSX source")
		report := flags.String("report", "", "starting workbook for an existing-report job")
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
		result, err = jobs.PreviewTableReport(ctx, jobs.Options{JobPath: flags.Arg(0), InputDirectory: *inputs, ReportPath: *report})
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
