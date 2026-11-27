package ooxml

import (
	"context"
	"encoding/binary"
	"encoding/xml"
	"errors"
	"fmt"
	"io"

	"officeroutines/internal/staging"
)

const (
	sharedStringsMemory = 1 << 20
	sharedIndexBytes    = 16
)

type sharedStrings struct {
	area   *staging.Area
	owned  bool
	values []string
	memory int
	count  int
	data   *staging.File
	index  *staging.File
	offset int64
}

func (book *Workbook) sharedValue(ctx context.Context, index int, area *staging.Area) (string, error) {
	if book.shared == nil {
		if book.sharedPart == "" {
			return "", fmt.Errorf("workbook references a missing shared string table")
		}
		book.shared = &sharedStrings{area: area}
		file, err := book.doc.parts[book.sharedPart].Open()
		if err != nil {
			return "", err
		}
		defer file.Close()
		if err := book.shared.read(ctx, file); err != nil {
			return "", err
		}
	}
	return book.shared.value(index)
}

func (strings *sharedStrings) read(ctx context.Context, file io.Reader) error {
	decoder := newXMLRecords(file)
	for {
		if err := ctx.Err(); err != nil {
			return err
		}
		token, err := decoder.token()
		if errors.Is(err, io.EOF) {
			return nil
		}
		if err != nil {
			return err
		}
		start, ok := token.(xml.StartElement)
		if !ok || start.Name.Local != "si" {
			continue
		}
		var item excelText
		if err := decoder.element(&item, start); err != nil {
			return err
		}
		if err := strings.add(item.value()); err != nil {
			return err
		}
		strings.count++
	}
}

func (strings *sharedStrings) add(value string) error {
	if strings.data == nil {
		cost := 32 + len(value)
		if strings.memory+cost <= sharedStringsMemory {
			strings.values = append(strings.values, value)
			strings.memory += cost
			return nil
		}
		if err := strings.spill(); err != nil {
			return err
		}
	}
	return strings.write(value)
}

func (strings *sharedStrings) spill() error {
	var err error
	if strings.area == nil {
		strings.area, err = staging.New("", 512<<20)
		if err != nil {
			return err
		}
		strings.owned = true
	}
	strings.data, err = strings.area.Create("strings-*.bin")
	if err != nil {
		return err
	}
	strings.index, err = strings.area.Create("strings-*.idx")
	if err != nil {
		return err
	}
	for _, value := range strings.values {
		if err := strings.write(value); err != nil {
			return err
		}
	}
	strings.values = nil
	return nil
}

func (strings *sharedStrings) write(value string) error {
	var record [sharedIndexBytes]byte
	binary.LittleEndian.PutUint64(record[:8], uint64(strings.offset))
	binary.LittleEndian.PutUint64(record[8:], uint64(len(value)))
	if _, err := strings.index.Write(record[:]); err != nil {
		return err
	}
	n, err := strings.data.Write([]byte(value))
	strings.offset += int64(n)
	return err
}

func (strings *sharedStrings) value(index int) (string, error) {
	if index < 0 || index >= strings.count {
		return "", fmt.Errorf("invalid shared string index %d", index)
	}
	if strings.data == nil {
		return strings.values[index], nil
	}
	var record [sharedIndexBytes]byte
	if _, err := strings.index.ReadAt(record[:], int64(index)*sharedIndexBytes); err != nil {
		return "", err
	}
	offset := binary.LittleEndian.Uint64(record[:8])
	value := make([]byte, binary.LittleEndian.Uint64(record[8:]))
	if len(value) == 0 {
		return "", nil
	}
	_, err := strings.data.ReadAt(value, int64(offset))
	return string(value), err
}

func (strings *sharedStrings) close() error {
	var err error
	for _, file := range []*staging.File{strings.data, strings.index} {
		if file != nil {
			err = errors.Join(err, file.Remove())
		}
	}
	if strings.owned {
		err = errors.Join(err, strings.area.Close())
	}
	return err
}
