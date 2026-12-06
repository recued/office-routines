package liveexcel

import (
	"context"
	"crypto/rand"
	"crypto/subtle"
	"encoding/json"
	"errors"
	"fmt"
	"net/http"
	"path/filepath"
	"regexp"
	"strings"
	"sync"
	"sync/atomic"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"

	"officeroutines/internal/data"
	"officeroutines/internal/officecmd"
	"officeroutines/internal/ooxml"
	"officeroutines/internal/recipes"
)

const (
	maxWorkbooks     = 8
	operationTimeout = 90 * time.Second
	// A large deck can take Office minutes to render as a PDF.
	exportTimeout = 10 * time.Minute
)

var (
	workbookAlias = regexp.MustCompile(`^[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}$`)
	errPairing    = errors.New("Enter the companion's current pairing code to enroll Excel.")
)

type hub struct {
	ctx         context.Context
	origin      string
	instance    string
	pair        string
	pairExpires time.Time
	enrollment  *workbookEnrollment
	active      chan struct{}
	recipeSlot  chan struct{}
	library     recipes.Library
	picker      string
	workbookJob func(context.Context, string, json.RawMessage) (any, error)
	documentJob func(context.Context, ooxml.App, string, json.RawMessage) (any, error)
	openDesktop func(context.Context) error
	mu          sync.Mutex
	peers       map[string]*peer
	aliases     map[string]*peer
}

const pairingCodeLifetime = 10 * time.Minute

type peer struct {
	conn               *websocket.Conn
	file               string
	binding            string
	app                ooxml.App
	officeCommands     bool
	cellValues         bool
	recipeSelection    bool
	recipeRowSelection bool
	recipeSum          bool
	recipeSumEdits     bool
	recipeSums         bool
	recipeNamedSums    bool
	recipeRowSums      bool
	recipePreview      bool
	slideCopies        bool
	alias              string // guarded by hub.mu
	revision           atomic.Uint64
	revoked            atomic.Bool
	ready              chan struct{}
	closed             chan struct{}
	mu                 sync.Mutex
	pending            *exchange
}

type exchange struct {
	id     string
	frames chan frame
	done   chan struct{}
}

func newHub(ctx context.Context, origin, pair string, enrollment *workbookEnrollment, library recipes.Library, picker string) *hub {
	return &hub{ctx: ctx, origin: origin, instance: rand.Text(), pair: pair, pairExpires: time.Now().Add(pairingCodeLifetime), enrollment: enrollment,
		active: make(chan struct{}, 1), recipeSlot: make(chan struct{}, 1), library: library,
		peers: make(map[string]*peer), aliases: make(map[string]*peer), picker: picker}
}

func (h *hub) connect(w http.ResponseWriter, r *http.Request) {
	if r.Header.Get("Origin") != h.origin {
		http.Error(w, "Excel pane must connect from the companion's origin", http.StatusForbidden)
		return
	}
	conn, err := websocket.Accept(w, r, nil)
	if err != nil {
		return
	}
	defer conn.CloseNow()
	conn.SetReadLimit(64 << 10)
	ctx, cancel := context.WithTimeout(h.ctx, 5*time.Second)
	defer cancel()
	var request hello
	if err := wsjson.Read(ctx, conn, &request); err != nil {
		return
	}
	h.mu.Lock()
	identity, err := h.authenticatePane(request)
	if err != nil {
		h.mu.Unlock()
		reply := frame{Type: "error", Message: err.Error()}
		if errors.Is(err, errPairing) {
			reply.Code = "pairing_required"
		}
		_ = wsjson.Write(ctx, conn, reply)
		return
	}
	p := &peer{conn: conn, file: identity.workbook, binding: rand.Text(), alias: identity.alias, app: identity.app,
		officeCommands: request.OfficeCommands, cellValues: request.CellValues, slideCopies: request.SlideCopies,
		recipeSelection: request.RecipeSelection, recipeRowSelection: request.RecipeRowSelection,
		recipeSum: request.RecipeSum, recipeSumEdits: request.RecipeSumEdits,
		recipeSums: request.RecipeSums, recipeNamedSums: request.RecipeNamedSums,
		recipeRowSums: request.RecipeRowSums, recipePreview: request.RecipePreview,
		ready: make(chan struct{}), closed: make(chan struct{})}
	if h.peers[identity.workbook] != nil {
		h.mu.Unlock()
		_ = wsjson.Write(ctx, conn, frame{Type: "error", Code: "workbook_connected", Message: "This workbook already has a connection."})
		return
	}
	if h.aliases[identity.alias] != nil || len(h.peers) >= maxWorkbooks {
		h.mu.Unlock()
		_ = wsjson.Write(ctx, conn, frame{Type: "error", Message: "The alias is already connected, or the companion has reached its workbook limit."})
		return
	}
	h.peers[identity.workbook] = p
	if identity.alias != "" {
		h.aliases[identity.alias] = p
	}
	if identity.enrollment != "" {
		h.pair = ""
	}
	h.mu.Unlock()
	defer func() {
		h.mu.Lock()
		if h.peers[identity.workbook] == p {
			delete(h.peers, identity.workbook)
		}
		if h.aliases[p.alias] == p {
			delete(h.aliases, p.alias)
		}
		close(p.closed)
		h.mu.Unlock()
	}()
	conn.SetReadLimit(maxFrameBytes)
	jobsAvailable := p.app == ooxml.Excel && h.workbookJob != nil || p.app != ooxml.Excel && h.documentJob != nil
	if err := wsjson.Write(ctx, conn, frame{Type: "ready", Workbook: identity.workbook, Alias: identity.alias,
		Binding: p.binding, Enrollment: identity.enrollment, Picker: h.picker != "",
		DesktopApp: jobsAvailable && h.openDesktop != nil, WorkbookJobs: jobsAvailable}); err != nil {
		return
	}
	close(p.ready)
	cancel()
	go p.keepAlive(h.ctx)
	for {
		var message frame
		if err := wsjson.Read(h.ctx, conn, &message); err != nil {
			return
		}
		if p.revoked.Load() {
			return
		}
		switch message.Type {
		case "invalidate":
			if message.Revision <= p.revision.Load() || message.ID != "" {
				return
			}
			p.revision.Store(message.Revision)
			continue
		case "alias":
			if message.ID != "" {
				return
			}
			reply := h.updateAlias(p, identity, message.Alias)
			replyCtx, finish := context.WithTimeout(h.ctx, 5*time.Second)
			err := wsjson.Write(replyCtx, conn, reply)
			finish()
			if err != nil {
				return
			}
			continue
		case "recipe":
			if message.ID == "" || message.Recipe == nil {
				return
			}
			h.handleRecipe(p, identity.workbook, message.ID, *message.Recipe)
			continue
		case "workbook-job":
			if message.ID == "" || len(message.Job) == 0 {
				return
			}
			h.handleWorkbookJob(p, identity.workbook, message.ID, message.Job)
			continue
		}
		p.mu.Lock()
		pending := p.pending
		p.mu.Unlock()
		if pending == nil || pending.id != message.ID {
			return
		}
		select {
		case pending.frames <- message:
		case <-pending.done:
			return
		case <-h.ctx.Done():
			return
		}
	}
}

type paneIdentity struct {
	workbook      string
	alias         string
	enrollment    string
	requiresAlias bool
	app           ooxml.App
}

func (h *hub) authenticatePane(request hello) (paneIdentity, error) {
	if request.Version != protocolVersion {
		return paneIdentity{}, fmt.Errorf("Update the OfficeRoutines add-in to connect to this companion.")
	}
	useCode := request.Enrollment == ""
	if useCode {
		if h.pair == "" || !time.Now().Before(h.pairExpires) ||
			subtle.ConstantTimeCompare([]byte(request.PairCode), []byte(h.pair)) != 1 {
			return paneIdentity{}, errPairing
		}
	} else if request.PairCode != "" ||
		subtle.ConstantTimeCompare([]byte(request.Enrollment), []byte(h.enrollment.token)) != 1 {
		return paneIdentity{}, errPairing
	}
	app := request.App
	if app == "" {
		app = ooxml.Excel
	}
	if app.Extension() == "" {
		return paneIdentity{}, fmt.Errorf("choose a supported Office app")
	}
	identity := paneIdentity{workbook: documentPath(request.Document), app: app}
	if app != ooxml.Excel && identity.workbook != "" && !strings.EqualFold(filepath.Ext(identity.workbook), app.Extension()) {
		return paneIdentity{}, fmt.Errorf("%s panes require %s documents", app, app.Extension())
	}
	identity.requiresAlias = request.Document != "" && identity.workbook == ""
	alias, err := h.resolveAlias(identity, request.Workbook)
	if err != nil {
		return paneIdentity{}, err
	}
	identity.alias = alias
	if identity.workbook == "" {
		identity.workbook = "session:" + rand.Text()
	}
	if useCode {
		identity.enrollment = h.enrollment.token
	}
	return identity, nil
}

func (h *hub) resolveAlias(identity paneIdentity, alias string) (string, error) {
	if alias == "" {
		if identity.requiresAlias {
			return "", fmt.Errorf("Excel did not provide a local file path. Enter an alias for this workbook.")
		}
		return h.enrollment.byPath[identity.workbook], nil
	}
	if !workbookAlias.MatchString(alias) {
		return "", fmt.Errorf("Choose a valid workbook alias or leave it blank.")
	}
	if path := h.enrollment.aliases[alias]; path != "" && path != identity.workbook {
		return "", fmt.Errorf("That alias belongs to a different workbook path.")
	}
	return alias, nil
}

func (h *hub) updateAlias(p *peer, identity paneIdentity, requested string) frame {
	alias, err := h.resolveAlias(identity, requested)
	if err != nil {
		return frame{Type: "alias", Message: err.Error()}
	}
	h.mu.Lock()
	defer h.mu.Unlock()
	if p.revoked.Load() {
		return frame{Type: "alias", Message: "Excel enrollment was revoked."}
	}
	if owner := h.aliases[alias]; owner != nil && owner != p {
		return frame{Type: "alias", Message: "That alias is in use by another workbook."}
	}
	delete(h.aliases, p.alias)
	p.alias = alias
	if alias != "" {
		h.aliases[alias] = p
	}
	return frame{Type: "alias", Alias: alias}
}

func (p *peer) keepAlive(ctx context.Context) {
	interval := time.NewTicker(15 * time.Second)
	defer interval.Stop()
	for {
		select {
		case <-interval.C:
			ping, cancel := context.WithTimeout(ctx, 5*time.Second)
			err := p.conn.Ping(ping)
			cancel()
			if err != nil {
				_ = p.conn.CloseNow()
				return
			}
		case <-p.closed:
			return
		case <-ctx.Done():
			return
		}
	}
}

func (h *hub) lookup(workbook string) (*peer, error) {
	path := documentPath(workbook)
	h.mu.Lock()
	p := h.peers[workbook]
	if p == nil {
		p = h.aliases[workbook]
	}
	if p == nil {
		p = h.peers[h.enrollment.aliases[workbook]]
	}
	if p == nil && path != "" {
		p = h.peers[path]
	}
	h.mu.Unlock()
	if p != nil && p.connected() {
		return p, nil
	}
	return nil, fmt.Errorf("live document %q is disconnected; connect its OfficeRoutines pane", workbook)
}

func (h *hub) pairingCode() string {
	h.mu.Lock()
	defer h.mu.Unlock()
	if h.pair == "" || !time.Now().Before(h.pairExpires) {
		h.pair = rand.Text()
		h.pairExpires = time.Now().Add(pairingCodeLifetime)
	}
	return h.pair
}

func (h *hub) forgetEnrollment() (string, error) {
	h.mu.Lock()
	token := newEnrollmentToken()
	if err := writeEnrollment(h.enrollment.path, token, true); err != nil {
		h.mu.Unlock()
		return "", fmt.Errorf("rotate Excel enrollment: %w", err)
	}
	h.enrollment.token = token
	h.pair = rand.Text()
	h.pairExpires = time.Now().Add(pairingCodeLifetime)
	code := h.pair
	peers := make([]*peer, 0, len(h.peers))
	for _, pane := range h.peers {
		pane.revoked.Store(true)
		peers = append(peers, pane)
	}
	clear(h.peers)
	clear(h.aliases)
	h.mu.Unlock()
	for _, pane := range peers {
		_ = pane.conn.CloseNow()
	}
	return code, nil
}

func (p *peer) version() data.LiveVersion {
	return data.LiveVersion{Binding: p.binding, Revision: p.revision.Load()}
}

// run holds a single host-wide operation slot until the pane replies. A
// cancelled downstream reader stops receiving frames while Excel finishes.
func (h *hub) run(ctx context.Context, workbook string, request command, batch func(frame) error) (frame, error) {
	write := request.Patch != nil && !request.Patch.Preview || request.Text != nil && !request.Text.Preview ||
		request.Office != nil && (len(request.Office.Undo) != 0 || !officecmd.ReadOnly(request.Office.Commands)) ||
		request.Type == "office-save"
	officeCommand := strings.HasPrefix(request.Type, "office")
	select {
	case h.active <- struct{}{}:
		defer func() { <-h.active }()
	case <-ctx.Done():
		return frame{}, ctx.Err()
	case <-h.ctx.Done():
		return frame{}, h.ctx.Err()
	}
	if err := ctx.Err(); err != nil {
		return frame{}, err
	}
	p, err := h.lookup(workbook)
	if err != nil {
		return frame{}, err
	}
	app := ooxml.Excel
	if request.Text != nil {
		app = request.Text.App
	}
	if !officeCommand && p.app != app {
		return frame{}, fmt.Errorf("connect a %s document for this operation", app)
	}
	if request.Patch != nil {
		if request.Patch.PreviewRecipe != "" && !p.recipePreview {
			if request.Patch.PreviewID != "" {
				return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane and preview the targets again")
			}
			patch := *request.Patch
			patch.PreviewRecipe = ""
			request.Patch = &patch
		}
		if request.Patch.Selection != nil && !p.recipeSelection {
			return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane to run this selection recipe")
		}
		if request.Patch.Selection != nil && request.Patch.Selection.Row != nil && !p.recipeRowSelection {
			return frame{}, fmt.Errorf("keyed row selection needs the updated OfficeRoutines pane and ExcelApi 1.16")
		}
		if request.Patch.Sum != nil && !p.recipeSum {
			return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane to run this SUM recipe")
		}
		if request.Patch.Sum != nil && len(request.Patch.Rows) != 0 && !p.recipeSumEdits {
			return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane to run table edits followed by SUM")
		}
		if len(request.Patch.Sums) != 0 && !p.recipeSums {
			return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane to run multiple SUM formulas")
		}
		if request.Patch.HasNamedSumDestination() && !p.recipeNamedSums {
			return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane to run named SUM destinations")
		}
		if request.Patch.HasRowSumSource() && !p.recipeRowSums {
			return frame{}, fmt.Errorf("reopen the workbook with the updated OfficeRoutines pane to run keyed row SUMs")
		}
		if request.Patch.Version != p.version() {
			return frame{}, fmt.Errorf("live workbook %q changed or reconnected during the job; start a fresh job", workbook)
		}
	}
	// The socket lifetime is independent of the downstream HTTP request.
	timeout := operationTimeout
	if request.Type == "office-export" {
		timeout = exportTimeout
	}
	deadline, cancel := context.WithTimeout(h.ctx, timeout)
	defer cancel()
	request.ID = rand.Text()
	pending := &exchange{id: request.ID, frames: make(chan frame, 1), done: make(chan struct{})}
	p.mu.Lock()
	p.pending = pending
	p.mu.Unlock()
	defer func() {
		p.mu.Lock()
		p.pending = nil
		close(pending.done)
		p.mu.Unlock()
	}()
	if err := wsjson.Write(deadline, p.conn, request); err != nil {
		return frame{}, lostReply(workbook, write, err)
	}
	var streamErr error
	var snapshotRevision *uint64
	for {
		select {
		case message := <-pending.frames:
			switch message.Type {
			case "batch":
				if request.Type != "snapshot" || message.Batch == nil || batch == nil {
					_ = p.conn.CloseNow()
					return frame{}, lostReply(workbook, write, errors.New("unexpected Excel response"))
				}
				if streamErr == nil {
					if snapshotRevision == nil {
						snapshotRevision = new(message.Revision)
					}
					if message.Revision != *snapshotRevision {
						streamErr = errors.New("workbook revision differed between table batches")
					} else {
						streamErr = ctx.Err()
					}
					if streamErr == nil {
						streamErr = batch(message)
					}
				}
			case "export":
				if request.Type != "office-export" || batch == nil {
					_ = p.conn.CloseNow()
					return frame{}, lostReply(workbook, write, errors.New("unexpected Office response"))
				}
				if streamErr == nil {
					if streamErr = ctx.Err(); streamErr == nil {
						streamErr = batch(message)
					}
				}
			case "error":
				if message.Uncertain {
					return frame{}, lostReply(workbook, true, errors.New(message.Message))
				}
				return frame{}, fmt.Errorf("live workbook %q: %s", workbook, message.Message)
			case "done":
				if request.Patch != nil && request.Patch.PreviewRecipe != "" &&
					(!data.ValidPreviewID(message.PreviewID) || (!request.Patch.Preview && message.PreviewID != request.Patch.PreviewID)) {
					return frame{}, lostReply(workbook, write, errors.New("the pane did not confirm the recipe preview"))
				}
				if request.Patch != nil && request.Patch.Selection != nil && message.Selection == "" {
					return frame{}, lostReply(workbook, write, errors.New("the pane did not confirm the requested selection"))
				}
				if request.Patch != nil && request.Patch.Sum != nil &&
					(message.Sum == nil || message.Sum.Formula == "" || (!request.Patch.Preview && message.Sum.Value == nil) ||
						!matchesSumSource(request.Patch.Sum.RowSource, *message.Sum) ||
						((request.Patch.Sum.Destination.Name != "" || request.Patch.Sum.RowSource != nil) &&
							!matchesSumDestination(request.Patch.Sum.Destination, *message.Sum))) {
					return frame{}, lostReply(workbook, write, errors.New("the pane did not confirm the requested SUM"))
				}
				if request.Patch != nil && len(request.Patch.Sums) != 0 && !confirmedSums(request.Patch, message.Sums) {
					return frame{}, lostReply(workbook, write, errors.New("the pane did not confirm every requested SUM"))
				}
				if request.Type == "snapshot" && (snapshotRevision == nil || *snapshotRevision != message.Revision || p.revision.Load() > message.Revision) {
					return frame{}, fmt.Errorf("live workbook %q changed during snapshot; rerun the job", workbook)
				}
				message.Binding = p.binding
				return message, streamErr
			default:
				_ = p.conn.CloseNow()
				return frame{}, lostReply(workbook, write, errors.New("unexpected Excel response"))
			}
		case <-p.closed:
			return frame{}, lostReply(workbook, write, errors.New("Office pane disconnected"))
		case <-deadline.Done():
			_ = p.conn.CloseNow()
			return frame{}, lostReply(workbook, write, deadline.Err())
		}
	}
}

func confirmedSums(patch *data.LivePatch, sums []data.ExcelSumResult) bool {
	if len(sums) != len(patch.Sums) {
		return false
	}
	for i, sum := range sums {
		want := patch.Sums[i]
		if sum.Formula == "" || (!patch.Preview && sum.Value == nil) ||
			!matchesSumDestination(want.Destination, sum) || !matchesSumSource(want.RowSource, sum) {
			return false
		}
	}
	return true
}

func matchesSumSource(want *data.ExcelRowSource, sum data.ExcelSumResult) bool {
	return want == nil || (len(sum.SourceCells) == len(want.Columns) && sum.Source.Worksheet != "" && sum.Source.Range == "")
}

func matchesSumDestination(want data.ExcelCellRef, sum data.ExcelSumResult) bool {
	if want.Name != "" {
		return strings.EqualFold(sum.DestinationName, want.Name) && sum.Destination.Name == "" && sum.Destination.Validate() == nil
	}
	return sum.DestinationName == "" && strings.EqualFold(sum.Destination.Worksheet, want.Worksheet) &&
		strings.EqualFold(sum.Destination.Cell, strings.ReplaceAll(want.Cell, "$", ""))
}

func lostReply(workbook string, write bool, err error) error {
	if write {
		return &unverifiedWrite{workbook: workbook, cause: err}
	}
	return fmt.Errorf("live document %q operation ended: %w", workbook, err)
}

type unverifiedWrite struct {
	workbook string
	cause    error
}

func (err *unverifiedWrite) Error() string {
	if err.workbook == "" {
		return err.cause.Error()
	}
	return fmt.Sprintf("live document %q write outcome could not be verified. Inspect the document before retrying: %v", err.workbook, err.cause)
}

func (err *unverifiedWrite) Unwrap() error { return err.cause }

// WriteUnconfirmed reports whether Office may have accepted a write without a verified reply.
func WriteUnconfirmed(err error) bool {
	var write *unverifiedWrite
	return errors.As(err, &write)
}
