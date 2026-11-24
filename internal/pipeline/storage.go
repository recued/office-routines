package pipeline

import (
	"context"
	"database/sql"
	"errors"
	"fmt"
	"net/url"
	"os"
	"path/filepath"
	"strings"

	"modernc.org/sqlite"
	sqlite3 "modernc.org/sqlite/lib"
)

const (
	pageSize             = 4096
	defaultWorkspaceDisk = 512 << 20
)

type Storage struct {
	Mode        string `json:"mode,omitempty"`
	MemoryBytes int64  `json:"memory_bytes,omitempty"`
	DiskBytes   int64  `json:"disk_bytes,omitempty"`
}

type workspace struct {
	options Storage
	path    string
	db      *sql.DB
	conn    *sql.Conn
	disk    bool
}

func openWorkspace(ctx context.Context, path string, options Storage) (*workspace, error) {
	if options.Mode == "" {
		options.Mode = "auto"
	}
	switch options.Mode {
	case "auto", "memory", "disk":
	default:
		return nil, fmt.Errorf("unknown workspace mode %q", options.Mode)
	}
	if options.MemoryBytes == 0 {
		options.MemoryBytes = 64 << 20
	}
	if options.DiskBytes == 0 {
		options.DiskBytes = defaultWorkspaceDisk
	}
	if options.MemoryBytes < 2*pageSize || options.DiskBytes < 2*pageSize {
		return nil, fmt.Errorf("workspace quotas must fit at least two database pages")
	}
	store := &workspace{options: options, path: path}
	var err error
	store.disk = options.Mode == "disk"
	store.db, store.conn, err = store.connect(ctx, store.disk)
	if err != nil {
		return nil, err
	}
	return store, nil
}

func (store *workspace) connect(ctx context.Context, disk bool) (*sql.DB, *sql.Conn, error) {
	dsn := ":memory:"
	bytes := store.options.MemoryBytes
	if disk {
		path := filepath.ToSlash(store.path)
		uri := url.URL{Scheme: "file", Path: "/" + strings.TrimPrefix(path, "/")}
		dsn = uri.String()
		bytes = store.options.DiskBytes
	}
	db, err := sql.Open("sqlite", dsn)
	if err != nil {
		return nil, nil, err
	}
	conn, err := db.Conn(ctx)
	if err != nil {
		db.Close()
		return nil, nil, err
	}
	fail := func(err error) (*sql.DB, *sql.Conn, error) {
		conn.Close()
		db.Close()
		return nil, nil, err
	}
	pragmas := []string{"PRAGMA page_size = 4096", "PRAGMA temp_store = MEMORY"}
	if disk {
		// The database lives in a private disposable workspace.
		cacheKiB := max(1, min(store.options.MemoryBytes/1024, 8192))
		pragmas = append(pragmas, "PRAGMA journal_mode = OFF", "PRAGMA synchronous = OFF",
			fmt.Sprintf("PRAGMA cache_size = -%d", cacheKiB))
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

func (store *workspace) exec(ctx context.Context, statement string, args ...any) error {
	_, err := store.conn.ExecContext(ctx, statement, args...)
	if err == nil {
		return nil
	}
	var sqliteErr *sqlite.Error
	if !errors.As(err, &sqliteErr) || sqliteErr.Code()&0xff != sqlite3.SQLITE_FULL {
		return err
	}
	if store.disk || store.options.Mode == "memory" {
		return fmt.Errorf("%s workspace quota was reached: %w", store.mode(), err)
	}
	if err := store.spill(ctx); err != nil {
		return err
	}
	return store.exec(ctx, statement, args...)
}

func (store *workspace) spill(ctx context.Context) error {
	var pages, size int64
	if err := store.conn.QueryRowContext(ctx, "PRAGMA page_count").Scan(&pages); err != nil {
		return err
	}
	if err := store.conn.QueryRowContext(ctx, "PRAGMA page_size").Scan(&size); err != nil {
		return err
	}
	if pages > store.options.DiskBytes/size {
		return fmt.Errorf("existing tables exceed the disk workspace quota")
	}
	if _, err := store.conn.ExecContext(ctx, "VACUUM INTO ?", store.path); err != nil {
		return fmt.Errorf("move tables to the disk workspace: %w", err)
	}
	info, err := os.Stat(store.path)
	if err != nil {
		return err
	}
	if info.Size() > store.options.DiskBytes {
		return fmt.Errorf("disk workspace exceeds its quota")
	}
	db, conn, err := store.connect(ctx, true)
	if err != nil {
		return err
	}
	closeErr := store.close()
	store.db, store.conn, store.disk = db, conn, true
	return closeErr
}

func (store *workspace) mode() string {
	if store.disk {
		return "disk"
	}
	return "memory"
}

func (store *workspace) close() error {
	return errors.Join(store.conn.Close(), store.db.Close())
}
