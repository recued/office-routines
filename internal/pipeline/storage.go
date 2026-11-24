package pipeline

import (
	"context"
	"database/sql"
	"errors"
	"fmt"
	"iter"
	"math/big"
	"net/url"
	"strconv"
	"sync/atomic"

	sqlite "github.com/ncruces/go-sqlite3"
	"github.com/ncruces/go-sqlite3/driver"
	"github.com/ncruces/go-sqlite3/vfs"
	"officerelay/internal/staging"
)

const (
	pageSize             = 4096
	defaultWorkspaceDisk = 512 << 20
	workspaceFileName    = "tables.sqlite"
	sqliteOverheadBytes  = 16 << 20
)

type Storage struct {
	Mode        string `json:"mode,omitempty"`
	MemoryBytes int64  `json:"memory_bytes,omitempty"`
	DiskBytes   int64  `json:"disk_bytes,omitempty"`
}

func (options Storage) normalized() (Storage, error) {
	if options.Mode == "" {
		options.Mode = "auto"
	}
	switch options.Mode {
	case "auto", "memory", "disk":
	default:
		return options, fmt.Errorf("unknown workspace mode %q", options.Mode)
	}
	if options.MemoryBytes == 0 {
		options.MemoryBytes = 64 << 20
	}
	if options.DiskBytes == 0 {
		options.DiskBytes = defaultWorkspaceDisk
	}
	if options.MemoryBytes < 2*pageSize || options.DiskBytes < 2*pageSize {
		return options, fmt.Errorf("workspace quotas must fit at least two database pages")
	}
	if options.MemoryBytes > 1<<30 {
		return options, fmt.Errorf("workspace memory page budget must be at most 1 GiB")
	}
	return options, nil
}

type workspace struct {
	options Storage
	area    *staging.Area
	vfsName string
	db      *sql.DB
	conn    *sql.Conn
	disk    bool
}

var workspaceNumber atomic.Uint64

func openWorkspace(ctx context.Context, area *staging.Area, options Storage) (*workspace, error) {
	name := "officerelay-" + strconv.FormatUint(workspaceNumber.Add(1), 10)
	vfs.Register(name, workspaceVFS{area: area})
	store := &workspace{options: options, area: area, vfsName: name, disk: options.Mode == "disk"}
	db, conn, err := store.connect(ctx, store.disk)
	if err != nil {
		vfs.Unregister(name)
		return nil, err
	}
	store.db, store.conn = db, conn
	return store, nil
}

func (store *workspace) dsn(disk bool) string {
	query := url.Values{"vfs": []string{store.vfsName}}
	if !disk {
		query.Set("mode", "memory")
	}
	return "file:" + workspaceFileName + "?" + query.Encode()
}

func (store *workspace) heapLimit(disk bool) int64 {
	pages := store.options.MemoryBytes
	if disk {
		pages = min(pages, 8<<20)
	}
	const granularity = 64 << 10
	return (pages + sqliteOverheadBytes + granularity - 1) / granularity * granularity
}

func (store *workspace) connect(ctx context.Context, disk bool) (*sql.DB, *sql.Conn, error) {
	db, err := driver.Open(store.dsn(disk), func(conn *sqlite.Conn) error {
		conn.Limit(sqlite.LIMIT_LENGTH, staging.RecordBytes)
		return conn.CreateAggregateFunction("exact_sum", 1, sqlite.DETERMINISTIC|sqlite.INNOCUOUS, exactSum)
	})
	if err != nil {
		return nil, nil, err
	}
	db.SetMaxOpenConns(1)
	conn, err := db.Conn(sqlite.WithMaxMemory(ctx, store.heapLimit(disk)))
	if err != nil {
		db.Close()
		return nil, nil, err
	}
	fail := func(err error) (*sql.DB, *sql.Conn, error) {
		conn.Close()
		db.Close()
		return nil, nil, store.limitError(err)
	}
	cacheKiB := max(1, min(store.options.MemoryBytes/1024, 8192))
	pragmas := []string{"PRAGMA page_size = 4096", "PRAGMA temp_store = FILE",
		fmt.Sprintf("PRAGMA cache_size = -%d", cacheKiB)}
	bytes := store.options.MemoryBytes
	if disk {
		bytes = store.options.DiskBytes
		// Failure discards the job. There is no persistent database to recover.
		pragmas = append(pragmas, "PRAGMA journal_mode = OFF", "PRAGMA synchronous = OFF")
	}
	for _, statement := range pragmas {
		if _, err := conn.ExecContext(ctx, statement); err != nil {
			return fail(err)
		}
	}
	var actualSize, maxPages int64
	if err := conn.QueryRowContext(ctx, "PRAGMA page_size").Scan(&actualSize); err != nil {
		return fail(err)
	}
	pages := bytes / actualSize
	if err := conn.QueryRowContext(ctx, fmt.Sprintf("PRAGMA max_page_count = %d", pages)).Scan(&maxPages); err != nil {
		return fail(err)
	}
	if maxPages > pages {
		return fail(fmt.Errorf("workspace already exceeds the configured quota"))
	}
	return db, conn, nil
}

// Widen the accumulator so intermediate overflow cannot reject a final total
// that fits the declared 64-bit column. SQLite coerces a null input to zero.
func exactSum(ctx *sqlite.Context, rows iter.Seq[[]sqlite.Value]) {
	var sum, term big.Int
	for row := range rows {
		sum.Add(&sum, term.SetInt64(row[0].Int64()))
	}
	if !sum.IsInt64() {
		ctx.ResultError(errors.New("group total exceeds the exact 64-bit range"))
		return
	}
	ctx.ResultInt64(sum.Int64())
}

func (store *workspace) limitError(err error) error {
	if err == nil {
		return nil
	}
	if store.area.Full() {
		return fmt.Errorf("%w: %v", staging.ErrLimit, err)
	}
	if errors.Is(err, sqlite.NOMEM) {
		return fmt.Errorf("SQLite workspace memory budget reached: %w", err)
	}
	if errors.Is(err, sqlite.FULL) {
		return fmt.Errorf("%s workspace quota was reached: %w", store.mode(), err)
	}
	return err
}

func (store *workspace) exec(ctx context.Context, statement string, args ...any) error {
	_, err := store.conn.ExecContext(ctx, statement, args...)
	if !errors.Is(err, sqlite.FULL) || store.area.Full() || store.disk || store.options.Mode == "memory" {
		return store.limitError(err)
	}
	if err := store.spill(ctx); err != nil {
		return err
	}
	_, err = store.conn.ExecContext(ctx, statement, args...)
	return store.limitError(err)
}

func (store *workspace) spill(ctx context.Context) error {
	err := store.conn.Raw(func(connection any) error {
		source := connection.(driver.Conn).Raw()
		previous := source.SetInterrupt(ctx)
		defer source.SetInterrupt(previous)
		return source.Backup("main", store.dsn(true))
	})
	if err != nil {
		return fmt.Errorf("move tables to the disk workspace: %w", store.limitError(err))
	}
	if err := store.closeConnection(); err != nil {
		return err
	}
	store.disk = true
	store.db, store.conn, err = store.connect(ctx, true)
	return err
}

func (store *workspace) mode() string {
	if store.disk {
		return "disk"
	}
	return "memory"
}

func (store *workspace) closeConnection() error {
	if store.conn == nil {
		return nil
	}
	err := errors.Join(store.conn.Close(), store.db.Close())
	store.conn, store.db = nil, nil
	return err
}

func (store *workspace) close() error {
	err := store.closeConnection()
	vfs.Unregister(store.vfsName)
	return err
}
