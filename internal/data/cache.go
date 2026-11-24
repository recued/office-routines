package data

import (
	"container/list"
	"crypto/sha256"
	"sync"
)

const DefaultCacheBytes = 16 << 20

const (
	maxCachedProjectionBytes = 2 << 20
	entryOverhead            = 256
)

type cacheKey [sha256.Size]byte

type cacheEntry struct {
	key   cacheKey
	rows  projectedRows
	bytes int
}

// Cache retains immutable projected rows in least-recently-used order.
// Its budget charges the retained bytes and a fixed allowance per entry.
type Cache struct {
	budget int
	mu     sync.Mutex
	bytes  int
	order  list.List
	items  map[cacheKey]*list.Element
}

func NewCache(budget int) *Cache {
	if budget <= entryOverhead {
		return nil
	}
	return &Cache{budget: budget, items: make(map[cacheKey]*list.Element)}
}

func (cache *Cache) entryLimit() int {
	if cache == nil {
		return 0
	}
	return min(cache.budget-entryOverhead, maxCachedProjectionBytes)
}

func (cache *Cache) get(key cacheKey) (projectedRows, bool) {
	cache.mu.Lock()
	defer cache.mu.Unlock()
	item, found := cache.items[key]
	if !found {
		return projectedRows{}, false
	}
	cache.order.MoveToFront(item)
	return item.Value.(cacheEntry).rows, true
}

func (cache *Cache) add(key cacheKey, rows projectedRows) {
	cache.mu.Lock()
	defer cache.mu.Unlock()
	bytes := cap(rows.payload) + len(rows.format.Sheet) + len(rows.format.Table) + entryOverhead
	if bytes > cache.budget {
		return
	}
	if old, exists := cache.items[key]; exists {
		cache.remove(old)
	}
	for bytes > cache.budget-cache.bytes {
		cache.remove(cache.order.Back())
	}
	cache.items[key] = cache.order.PushFront(cacheEntry{key: key, rows: rows, bytes: bytes})
	cache.bytes += bytes
}

func (cache *Cache) remove(item *list.Element) {
	entry := cache.order.Remove(item).(cacheEntry)
	delete(cache.items, entry.key)
	cache.bytes -= entry.bytes
}
