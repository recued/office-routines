package main

import (
	"context"
	"encoding/json"
	"flag"
	"fmt"
	"os"
	"os/signal"
	"syscall"

	"github.com/modelcontextprotocol/go-sdk/mcp"

	"officeroutines/internal/appconfig"
	"officeroutines/internal/data"
	"officeroutines/internal/filescope"
	"officeroutines/internal/jobmcp"
	"officeroutines/internal/jobs"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/officecli"
	"officeroutines/internal/recipes"
)

func main() {
	if len(os.Args) > 1 && os.Args[1] == "job" {
		os.Exit(runJob(os.Args[2:]))
	}
	path, err := officecli.Resolve()
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		os.Exit(1)
	}
	code, err := officecli.Passthrough(path, os.Args[1:])
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
	}
	os.Exit(code)
}

func runJob(args []string) int {
	usage := `Usage: ofrt job run [--inputs path] [--output path] [--excel connection.json] [--report workbook.xlsx] job.json
       ofrt job report inspect --inputs path --workbook workbook.xlsx [--input-sheet name | --input-table name]
       ofrt job report preview [--inputs path] [--report workbook.xlsx] job.json
       ofrt job amounts inspect workbook.xlsx | preview job.json
       ofrt job recipes [--recipes directory] list|show|import|delete|export-rollback [arguments]
       ofrt job apply [--preview] [--output directory | --in-place | --workbook path] recipe [file.xlsx ...]
       ofrt job write-total [--preview] [--output directory | --in-place | --workbook path] total.json [file.xlsx ...]
       ofrt job version
       ofrt job doctor [--excel connection.json | --officecli-path]
       ofrt job local-cert --directory new-directory
       ofrt job pairing-code|forget-excel [--excel connection.json]
       ofrt job mcp [--cache-bytes bytes] [--excel connection.json] [--recipes directory]
                    [--listen host:port --token-file file [--cert file --key file]]
                    [--allow-folder directory ...]
       ofrt job mcp --listen host:port --private-https directory --endpoint https://host:port/mcp
       ofrt job mcp install <app> [--excel connection.json] [--recipes directory] [--allow-folder directory ...]
       ofrt job mcp uninstall <app> | ofrt job mcp list
       ofrt job serve --cert file --key file --addin directory --connection file [--workbooks aliases.json] [--enrollment file] [--recipes directory]`
	if len(args) == 0 || args[0] == "--help" || args[0] == "-h" {
		fmt.Fprintln(os.Stdout, usage)
		return 0
	}
	if args[0] == "mcp" {
		if len(args) > 1 && (args[1] == "install" || args[1] == "uninstall" || args[1] == "list") {
			return runAgentSetup(args[1], args[2:])
		}
		return runJobMCP(args[1:])
	}
	if args[0] == "serve" {
		return runExcelService(args[1:])
	}
	if args[0] == "recipes" {
		return runRecipes(args[1:])
	}
	if args[0] == "apply" || args[0] == "write-total" {
		return runRecipeApply(args[0], args[1:])
	}
	switch args[0] {
	case "report":
		return runReport(args[1:])
	case "amounts":
		return runAmounts(args[1:])
	case "version", "doctor", "pairing-code", "forget-excel":
		return runLocalControl(args[0], args[1:])
	case "local-cert":
		return runLocalCertificate(args[1:])
	}
	if args[0] != "run" {
		fmt.Fprintln(os.Stderr, usage)
		return 2
	}
	flags := flag.NewFlagSet("ofrt job run", flag.ContinueOnError)
	flags.Usage = func() { fmt.Fprintln(flags.Output(), usage) }
	inputs := flags.String("inputs", "", "directory for relative input paths, or a replacement XLSX source for an XLSX-backed report job")
	output := flags.String("output", "", "path for the new file or results directory")
	report := flags.String("report", "", "starting workbook for an existing-report job")
	excel := flags.String("excel", appconfig.Env("EXCEL_CONNECTION"), "Excel companion connection file")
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
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt)
	defer stop()
	receipt, err := jobs.Run(ctx, jobs.Options{
		JobPath: flags.Arg(0), InputDirectory: *inputs, OutputPath: *output, ReportPath: *report,
	}, nil, *excel)
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	if err := json.NewEncoder(os.Stdout).Encode(receipt); err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	return 0
}

func runJobMCP(args []string) int {
	flags := flag.NewFlagSet("ofrt job mcp", flag.ContinueOnError)
	budget := flags.Int("cache-bytes", data.DefaultCacheBytes, "RAM cache budget in bytes, or 0 to disable")
	excel := flags.String("excel", appconfig.Env("EXCEL_CONNECTION"), "Office companion connection file")
	recipeDirectory := flags.String("recipes", "", "directory for saved Office recipes")
	var httpOptions jobmcp.HTTPOptions
	flags.StringVar(&httpOptions.Listen, "listen", "", "serve Streamable HTTP MCP at host:port/mcp instead of stdio")
	flags.StringVar(&httpOptions.TokenFile, "token-file", "", "private file containing the HTTP MCP bearer token")
	flags.StringVar(&httpOptions.Certificate, "cert", "", "TLS certificate in PEM format for HTTP MCP")
	flags.StringVar(&httpOptions.PrivateKey, "key", "", "TLS private key in PEM format for HTTP MCP")
	flags.StringVar(&httpOptions.PrivateHTTPS, "private-https", "", "persistent private HTTPS profile and agent setup file directory")
	flags.StringVar(&httpOptions.Endpoint, "endpoint", "", "HTTPS /mcp URL the agent will use with --private-https")
	var folders []string
	flags.Func("allow-folder", "allow MCP saved-file access in this directory (repeatable)", func(path string) error {
		if path == "" {
			return fmt.Errorf("choose a directory")
		}
		folders = append(folders, path)
		return nil
	})
	if err := flags.Parse(args); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() != 0 || *budget < 0 {
		flags.Usage()
		return 2
	}
	if httpOptions.Listen == "" && (httpOptions.TokenFile != "" || httpOptions.Certificate != "" ||
		httpOptions.PrivateKey != "" || httpOptions.PrivateHTTPS != "" || httpOptions.Endpoint != "") {
		fmt.Fprintln(os.Stderr, "ofrt: HTTP MCP options require --listen")
		return 2
	}
	signals := []os.Signal{os.Interrupt}
	if httpOptions.Listen != "" {
		signals = append(signals, syscall.SIGTERM)
	}
	ctx, stop := signal.NotifyContext(context.Background(), signals...)
	defer stop()
	library, err := recipes.Open(*recipeDirectory)
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	var scope *filescope.Scope
	if httpOptions.Listen != "" || len(folders) != 0 {
		scope, err = filescope.New(folders)
		if err != nil {
			fmt.Fprintln(os.Stderr, "ofrt:", err)
			return 1
		}
	}
	server := jobmcp.NewServer(data.NewCache(*budget), *excel, library, scope)
	if httpOptions.Listen != "" {
		err = jobmcp.ServeHTTP(ctx, server, httpOptions, os.Stderr)
	} else if err = server.Run(ctx, &mcp.StdioTransport{}); ctx.Err() != nil {
		return 0
	}
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	return 0
}

func runExcelService(args []string) int {
	flags := flag.NewFlagSet("ofrt job serve", flag.ContinueOnError)
	var options liveexcel.ServeOptions
	options.WorkbookJob = jobs.RunWorkbookPane
	options.DocumentJob = jobs.RunDocumentPane
	flags.IntVar(&options.Port, "port", liveexcel.DefaultPort, "loopback port used by the Office add-in manifests")
	flags.StringVar(&options.Transport, "transport", "", "loopback transport: http by default, or https with a certificate and key")
	flags.StringVar(&options.Certificate, "cert", "", "localhost certificate in PEM format")
	flags.StringVar(&options.PrivateKey, "key", "", "localhost private key in PEM format")
	flags.StringVar(&options.Assets, "addin", "", "built Office add-in directory")
	flags.StringVar(&options.ConnectionFile, "connection", appconfig.Env("EXCEL_CONNECTION"), "companion connection file")
	flags.StringVar(&options.EnrollmentFile, "enrollment", "", "persistent Office pane enrollment file")
	flags.StringVar(&options.Workbooks, "workbooks", "", "optional JSON mapping of Excel aliases to saved paths")
	flags.StringVar(&options.RecipeDirectory, "recipes", "", "directory for saved Office recipes")
	desktop := flags.String("desktop", "", "path to the installed desktop app launcher")
	flags.BoolVar(&options.HidePairingCode, "private-pairing-code", false, "keep the pairing code out of service logs")
	if err := flags.Parse(args); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() != 0 || options.Assets == "" || options.ConnectionFile == "" {
		flags.Usage()
		return 2
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt, syscall.SIGTERM)
	defer stop()
	options.OpenDesktop = liveexcel.DesktopLauncher(*desktop)
	if err := liveexcel.Serve(ctx, options, os.Stderr); err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	return 0
}
