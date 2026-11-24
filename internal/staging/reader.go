package staging

import (
	"fmt"
	"io"
)

// RecordBytes bounds a streaming decoder's largest individual record.
const RecordBytes = 4 << 20

type RecordReader struct {
	source    io.Reader
	remaining int
}

func NewRecordReader(source io.Reader) *RecordReader {
	return &RecordReader{source: source, remaining: RecordBytes}
}

// Reset starts a new record. A caller that buffers input can read ahead by
// its buffer size, so the underlying read count is an upper-bound guard.
func (r *RecordReader) Reset() { r.remaining = RecordBytes }

func (r *RecordReader) Read(p []byte) (int, error) {
	if len(p) == 0 {
		return 0, nil
	}
	if r.remaining == 0 {
		return 0, fmt.Errorf("input record exceeds %d bytes", RecordBytes)
	}
	n, err := r.source.Read(p[:min(len(p), r.remaining)])
	r.remaining -= n
	return n, err
}
