package liveexcel

import (
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"os/exec"
	"time"

	"github.com/coder/websocket/wsjson"
	"officeroutines/internal/data"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

type recipeRequest struct {
	Action  string          `json:"action"`
	Name    string          `json:"name,omitempty"`
	Draft   *recipes.Recipe `json:"draft,omitempty"`
	Total   *recipes.Total  `json:"total,omitempty"`
	Options recipes.Options `json:"options,omitempty"`
}

type recipeReply struct {
	Names   []string         `json:"names,omitempty"`
	Draft   *recipes.Recipe  `json:"draft,omitempty"`
	Receipt *recipes.Receipt `json:"receipt,omitempty"`
	Runs    []recipes.Run    `json:"runs,omitempty"`
	Paths   []string         `json:"paths,omitempty"`
}

func (h *hub) handleRecipe(p *peer, workbook, id string, request recipeRequest) {
	respond := func(reply *recipeReply, err error) {
		message := frame{Type: "recipe", ID: id, Recipes: reply}
		if err != nil {
			message.Message = err.Error()
		}
		ctx, cancel := context.WithTimeout(h.ctx, 5*time.Second)
		defer cancel()
		if err := wsjson.Write(ctx, p.conn, message); err != nil {
			_ = p.conn.CloseNow()
		}
	}
	if request.Action == "runs" {
		runs, err := h.library.RecentRuns(h.origin, h.instance)
		respond(&recipeReply{Runs: runs}, err)
		return
	}

	select {
	case h.recipeSlot <- struct{}{}:
	default:
		respond(nil, fmt.Errorf("another recipe request is running"))
		return
	}

	// A live replay waits for responses on this same socket. Keep reading
	// workbook frames while the request runs.
	go func() {
		ctx, cancel := context.WithTimeout(h.ctx, 10*time.Minute)
		defer cancel()
		reply, err := h.runRecipe(ctx, p, workbook, request)
		<-h.recipeSlot
		respond(reply, err)
	}()
}

func (h *hub) runRecipe(ctx context.Context, p *peer, workbook string, request recipeRequest) (*recipeReply, error) {
	if p.revoked.Load() {
		return nil, fmt.Errorf("Office enrollment was revoked")
	}
	switch request.Action {
	case "list":
		names, err := h.library.NamesFor(p.app)
		return &recipeReply{Names: names}, err
	case "get":
		recipe, err := h.library.Load(request.Name)
		if err == nil && recipe.Host() != p.app {
			return nil, fmt.Errorf("this recipe belongs to %s", recipe.Host())
		}
		return &recipeReply{Draft: &recipe}, err
	case "save":
		if request.Draft == nil {
			return nil, fmt.Errorf("a recipe draft is required")
		}
		if request.Draft.Host() != p.app {
			return nil, fmt.Errorf("save the recipe in its Office app")
		}
		return &recipeReply{}, h.library.Save(request.Name, *request.Draft)
	case "delete":
		recipe, err := h.library.Load(request.Name)
		if err != nil {
			return nil, err
		}
		if recipe.Host() != p.app {
			return nil, fmt.Errorf("this recipe belongs to %s", recipe.Host())
		}
		return &recipeReply{}, h.library.Delete(request.Name)
	case "pick-files", "pick-folder":
		return h.pickPaths(ctx, p, request.Action == "pick-folder")
	case "draft-total":
		if p.app != ooxml.Excel || request.Total == nil {
			return nil, fmt.Errorf("choose an Excel total to add to the recipe")
		}
		draft, err := request.Total.Recipe()
		return &recipeReply{Draft: &draft}, err
	case "apply", "write-total":
		options := request.Options
		options.ExpectedApp = p.app
		apply := h.library.Apply
		if request.Action == "write-total" {
			if p.app != ooxml.Excel || request.Total == nil {
				return nil, fmt.Errorf("choose an Excel total to write")
			}
			total, err := request.Total.Recipe()
			if err != nil {
				return nil, err
			}
			options.Name = recipes.WriteTotalName
			apply = total.Apply
		}
		if options.InPlace {
			return nil, fmt.Errorf("use the CLI for explicit in-place replay of closed XLSX files")
		}
		var live recipes.LiveBackend
		options.Workbook, options.Document = "", ""
		if len(options.Files) == 0 {
			if p.app == ooxml.Excel {
				options.Workbook = workbook
			} else {
				options.Document = workbook
			}
			live = paneReplay{hub: h, peer: p}
		}
		if options.Preview {
			result, err := apply(ctx, options, live)
			return &recipeReply{Receipt: &result}, err
		}
		run, err := h.library.StartRun(options, h.origin, h.instance)
		if err != nil {
			return nil, fmt.Errorf("save recipe run: %w", err)
		}
		result, err := apply(ctx, options, live)
		if receiptErr := h.library.FinishRun(run, result, err, WriteUnconfirmed(err)); receiptErr != nil {
			return nil, errors.Join(err, fmt.Errorf("could not save the recipe result; inspect the output or workbook before retrying: %w", receiptErr))
		}
		return &recipeReply{Receipt: &result}, err
	default:
		return nil, fmt.Errorf("unknown recipe action")
	}
}

func (h *hub) pickPaths(ctx context.Context, pane *peer, folder bool) (*recipeReply, error) {
	arg := "--pick-xlsx"
	if folder {
		arg = "--pick-folder"
	} else if pane.app == ooxml.WordApp {
		arg = "--pick-docx"
	} else if pane.app == ooxml.SlidesApp {
		arg = "--pick-pptx"
	}
	paths, err := h.pickFiles(ctx, pane, arg)
	return &recipeReply{Paths: paths}, err
}

func (h *hub) pickFiles(ctx context.Context, pane *peer, arg string) ([]string, error) {
	if h.picker == "" {
		return nil, fmt.Errorf("the Mac app supplies file selection; enter full paths in this setup")
	}
	ctx, cancel := context.WithCancel(ctx)
	defer cancel()
	go func() {
		select {
		case <-pane.closed:
			cancel()
		case <-ctx.Done():
		}
	}()
	output, err := exec.CommandContext(ctx, h.picker, arg).Output()
	if err != nil {
		return nil, fmt.Errorf("could not open the Mac file picker: %w", err)
	}
	var paths []string
	if len(output) > 64<<10 || json.Unmarshal(output, &paths) != nil {
		return nil, fmt.Errorf("file picker returned an invalid selection")
	}
	return paths, nil
}

type paneReplay struct {
	hub  *hub
	peer *peer
}

func (live paneReplay) Version(context.Context, string) (data.LiveVersion, error) {
	return live.peer.version(), nil
}

func (live paneReplay) Patch(ctx context.Context, patch data.LivePatch) (data.LiveWrite, error) {
	result, err := live.hub.run(ctx, patch.Workbook, command{Type: "patch", Patch: &patch}, nil)
	return data.LiveWrite{
		Rows: result.Rows, Cells: result.Cells, Syncs: result.Syncs, Selection: result.Selection, Sum: result.Sum, Sums: result.Sums,
		EditPreview: result.EditPreview, PreviewID: result.PreviewID,
	}, err
}
