package liveexcel

import (
	"context"
	"crypto/rand"
	"crypto/subtle"
	"errors"
	"fmt"
	"net/http"
	"regexp"
	"sync"
	"sync/atomic"
	"time"

	"github.com/coder/websocket"
	"github.com/coder/websocket/wsjson"

	"officerelay/internal/data"
)

const (
	maxWorkbooks     = 8
	operationTimeout = 90 * time.Second
)

var workbookAlias = regexp.MustCompile(`^[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}$`)

type hub struct {
	ctx    context.Context
	origin string
	pair   string
	active chan struct{}
	mu     sync.Mutex
	peers  map[string]*peer
}

type peer struct {
	conn     *websocket.Conn
	binding  string
	revision atomic.Uint64
	ready    chan struct{}
	closed   chan struct{}
	mu       sync.Mutex
	pending  *exchange
}

type exchange struct {
	id     string
	frames chan frame
	done   chan struct{}
}

func newHub(ctx context.Context, origin, pair string) *hub {
	return &hub{ctx: ctx, origin: origin, pair: pair, active: make(chan struct{}, 1), peers: make(map[string]*peer)}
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
	conn.SetReadLimit(4096)
	ctx, cancel := context.WithTimeout(h.ctx, 5*time.Second)
	defer cancel()
	var request hello
	if err := wsjson.Read(ctx, conn, &request); err != nil {
		return
	}
	if request.Version != protocolVersion || !workbookAlias.MatchString(request.Workbook) ||
		subtle.ConstantTimeCompare([]byte(request.PairCode), []byte(h.pair)) != 1 {
		_ = wsjson.Write(ctx, conn, frame{Type: "error", Message: "Check the pairing code, workbook alias, and add-in version."})
		return
	}
	p := &peer{conn: conn, binding: rand.Text(), ready: make(chan struct{}), closed: make(chan struct{})}
	h.mu.Lock()
	if h.peers[request.Workbook] != nil || len(h.peers) >= maxWorkbooks {
		h.mu.Unlock()
		_ = wsjson.Write(ctx, conn, frame{Type: "error", Message: "The workbook alias is in use or the companion has reached its workbook limit."})
		return
	}
	h.peers[request.Workbook] = p
	h.mu.Unlock()
	defer func() {
		h.mu.Lock()
		delete(h.peers, request.Workbook)
		close(p.closed)
		h.mu.Unlock()
	}()
	conn.SetReadLimit(maxFrameBytes)
	if err := wsjson.Write(ctx, conn, frame{Type: "ready", Binding: p.binding}); err != nil {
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
		if message.Type == "invalidate" {
			if message.Revision <= p.revision.Load() || message.ID != "" {
				return
			}
			p.revision.Store(message.Revision)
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
	h.mu.Lock()
	p := h.peers[workbook]
	h.mu.Unlock()
	if p != nil {
		select {
		case <-p.ready:
			return p, nil
		default:
		}
	}
	return nil, fmt.Errorf("live workbook %q is disconnected; connect its Excel pane", workbook)
}

func (p *peer) version() data.LiveVersion {
	return data.LiveVersion{Binding: p.binding, Revision: p.revision.Load()}
}

// run holds a single host-wide operation slot until the pane replies. A
// cancelled downstream reader stops receiving frames while Excel finishes.
func (h *hub) run(ctx context.Context, workbook string, request command, batch func(frame) error) (frame, error) {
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
	if request.Patch != nil && request.Patch.Version != p.version() {
		return frame{}, fmt.Errorf("live workbook %q changed or reconnected during the job; start a fresh job", workbook)
	}
	// The socket lifetime is independent of the downstream HTTP request.
	deadline, cancel := context.WithTimeout(h.ctx, operationTimeout)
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
		return frame{}, lostReply(workbook, request.Patch != nil, err)
	}
	var streamErr error
	var snapshotRevision *uint64
	for {
		select {
		case message := <-pending.frames:
			switch message.Type {
			case "batch":
				if request.Patch != nil || message.Batch == nil {
					_ = p.conn.CloseNow()
					return frame{}, lostReply(workbook, request.Patch != nil, errors.New("unexpected Excel response"))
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
			case "error":
				if message.Uncertain {
					return frame{}, lostReply(workbook, true, errors.New(message.Message))
				}
				return frame{}, fmt.Errorf("live workbook %q: %s", workbook, message.Message)
			case "done":
				if request.Patch == nil && (snapshotRevision == nil || *snapshotRevision != message.Revision || p.revision.Load() > message.Revision) {
					return frame{}, fmt.Errorf("live workbook %q changed during snapshot; rerun the job", workbook)
				}
				message.Binding = p.binding
				return message, streamErr
			default:
				_ = p.conn.CloseNow()
				return frame{}, lostReply(workbook, request.Patch != nil, errors.New("unexpected Excel response"))
			}
		case <-p.closed:
			return frame{}, lostReply(workbook, request.Patch != nil, errors.New("Excel pane disconnected"))
		case <-deadline.Done():
			_ = p.conn.CloseNow()
			return frame{}, lostReply(workbook, request.Patch != nil, deadline.Err())
		}
	}
}

func lostReply(workbook string, write bool, err error) error {
	if write {
		return fmt.Errorf("live workbook %q write outcome could not be verified; inspect the table before retrying: %w", workbook, err)
	}
	return fmt.Errorf("live workbook %q snapshot ended: %w", workbook, err)
}
