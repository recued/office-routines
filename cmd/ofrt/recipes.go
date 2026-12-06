package main

import (
	"bytes"
	"context"
	"encoding/json"
	"flag"
	"fmt"
	"io"
	"os"
	"os/signal"

	"officeroutines/internal/data"
	"officeroutines/internal/liveexcel"
	"officeroutines/internal/recipes"
)

func runRecipes(args []string) int {
	flags := flag.NewFlagSet("ofrt job recipes", flag.ContinueOnError)
	directory := flags.String("recipes", "", "directory for Office recipes")
	flags.Usage = func() {
		fmt.Fprintln(flags.Output(), "Usage: ofrt job recipes [--recipes directory] list | show name | import name recipe.json | delete name | export-rollback new-directory")
	}
	if err := flags.Parse(args); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	args = flags.Args()
	counts := map[string]int{"list": 1, "show": 2, "import": 3, "delete": 2, "export-rollback": 2}
	if len(args) == 0 || counts[args[0]] != len(args) {
		flags.Usage()
		return 2
	}
	library, err := recipes.Open(*directory)
	if err != nil {
		return recipeResult(nil, err)
	}
	switch args[0] {
	case "list":
		return recipeResult(library.Names())
	case "show":
		return recipeResult(library.Load(args[1]))
	case "export-rollback":
		return recipeResult(library.ExportRollback(args[1]))
	case "import":
		file, err := os.Open(args[2])
		if err != nil {
			return recipeResult(nil, err)
		}
		defer file.Close()
		recipe, err := recipes.Decode(file)
		if err == nil {
			err = library.Save(args[1], recipe)
		}
		return recipeResult(nil, err)
	case "delete":
		return recipeResult(nil, library.Delete(args[1]))
	}
	return 2
}

func runRecipeApply(command string, args []string) int {
	flags := flag.NewFlagSet("ofrt job "+command, flag.ContinueOnError)
	var options recipes.Options
	var directory, parameters string
	excel := flags.String("excel", os.Getenv("OFRT_EXCEL_CONNECTION"), "Excel companion connection file")
	if command == "apply" {
		flags.StringVar(&directory, "recipes", "", "directory for Office recipes")
		flags.StringVar(&parameters, "parameters", "", "JSON file containing recipe parameters")
		flags.StringVar(&options.Document, "document", "", "connected Word document or PowerPoint deck path or alias")
	}
	flags.StringVar(&options.Workbook, "workbook", "", "connected Excel workbook path or alias")
	flags.StringVar(&options.Output, "output", "", "new directory for verified Office copies")
	flags.BoolVar(&options.Preview, "preview", false, "check targets without writing")
	flags.Func("preview-id", "apply only while the Excel preview still matches", func(id string) error {
		if !data.ValidPreviewID(id) {
			return fmt.Errorf("enter a preview ID from an Excel recipe preview")
		}
		options.PreviewID = id
		return nil
	})
	flags.BoolVar(&options.InPlace, "in-place", false, "replace one closed XLSX after verification")
	flags.Usage = func() {
		if command == "write-total" {
			fmt.Fprintln(flags.Output(), "Usage: ofrt job write-total [flags] total.json [file.xlsx ...]")
		} else {
			fmt.Fprintln(flags.Output(), "Usage: ofrt job apply [flags] recipe [office-files ...]")
		}
		flags.PrintDefaults()
	}
	if err := flags.Parse(args); err != nil {
		if err == flag.ErrHelp {
			return 0
		}
		return 2
	}
	if flags.NArg() < 1 {
		flags.Usage()
		return 2
	}
	options.Name, options.Files = flags.Arg(0), flags.Args()[1:]
	if parameters != "" {
		file, err := os.Open(parameters)
		if err != nil {
			return recipeResult(nil, err)
		}
		defer file.Close()
		bytes, err := io.ReadAll(io.LimitReader(file, data.MaxLivePatchBytes+1))
		if err != nil {
			return recipeResult(nil, err)
		}
		if len(bytes) > data.MaxLivePatchBytes || json.Unmarshal(bytes, &options.Parameters) != nil || options.Parameters == nil {
			return recipeResult(nil, fmt.Errorf("expected one JSON object of recipe parameters within %d bytes", data.MaxLivePatchBytes))
		}
	}
	ctx, stop := signal.NotifyContext(context.Background(), os.Interrupt)
	defer stop()
	var live recipes.LiveBackend
	if *excel != "" && (options.Workbook != "" || options.Document != "") {
		client := liveexcel.NewClient(*excel)
		defer client.Close()
		live = client
	}
	if command == "write-total" {
		total, err := readTotal(options.Name)
		if err != nil {
			return recipeResult(nil, err)
		}
		options.Name = recipes.WriteTotalName
		return recipeResult(total.Apply(ctx, options, live))
	}
	library, err := recipes.Open(directory)
	if err != nil {
		return recipeResult(nil, err)
	}
	return recipeResult(library.Apply(ctx, options, live))
}

func readTotal(path string) (recipes.Recipe, error) {
	file, err := os.Open(path)
	if err != nil {
		return recipes.Recipe{}, err
	}
	defer file.Close()
	raw, err := io.ReadAll(io.LimitReader(file, data.MaxLivePatchBytes+1))
	if err != nil {
		return recipes.Recipe{}, err
	}
	decoder := json.NewDecoder(bytes.NewReader(raw))
	decoder.DisallowUnknownFields()
	var total recipes.Total
	if len(raw) > data.MaxLivePatchBytes {
		return recipes.Recipe{}, fmt.Errorf("total definition exceeds %d bytes", data.MaxLivePatchBytes)
	}
	if err := decoder.Decode(&total); err != nil {
		return recipes.Recipe{}, fmt.Errorf("read total definition: %w", err)
	}
	if err := decoder.Decode(new(json.RawMessage)); err != io.EOF {
		return recipes.Recipe{}, fmt.Errorf("the total definition needs one JSON object")
	}
	return total.Recipe()
}

func recipeResult(value any, err error) int {
	if err == nil && value != nil {
		err = json.NewEncoder(os.Stdout).Encode(value)
	}
	if err != nil {
		fmt.Fprintln(os.Stderr, "ofrt:", err)
		return 1
	}
	return 0
}
