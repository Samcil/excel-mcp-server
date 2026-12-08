package store

import (
	"context"
	"fmt"
	"path/filepath"
	"strings"
	"sync"

	"office-mcp/internal/brand"
	"office-mcp/internal/docx"
)

// ReadDocument runs fn on the parsed .docx document at path, cached per file
// version.
func (s *Store) ReadDocument(ctx context.Context, path string, fn func(*docx.Doc) error) error {
	if !strings.EqualFold(filepath.Ext(path), ".docx") {
		return fmt.Errorf("%s is not a Word document (.docx)", filepath.Base(path))
	}
	return s.cache.with(ctx, path, func() (any, func(), error) {
		doc, err := docx.Open(path)
		if err != nil {
			return nil, nil, err
		}
		return doc, func() {}, nil
	}, func(v any) error {
		doc, ok := v.(*docx.Doc)
		if !ok {
			return fmt.Errorf("%s is open as another kind of document", filepath.Base(path))
		}
		return fn(doc)
	})
}

// EditDocument serialises a mutation of path and evicts any cached parsed copy.
func (s *Store) EditDocument(ctx context.Context, path string, fn func() error) error {
	if !strings.EqualFold(filepath.Ext(path), ".docx") {
		return fmt.Errorf("%s is not a Word document (.docx)", filepath.Base(path))
	}
	mu, _ := s.edits.LoadOrStore(key(path), &sync.Mutex{})
	mu.(*sync.Mutex).Lock()
	defer mu.(*sync.Mutex).Unlock()
	defer s.cache.evict(path)
	s.cache.evict(path)
	return fn()
}

// CreateDocument creates a brand-new editorial .docx document at path.
func (s *Store) CreateDocument(ctx context.Context, path, title, subtitle, meta string, blocks []docx.WriteBlock, overwrite bool) error {
	return s.CreateDocumentWithBrand(ctx, path, title, subtitle, meta, blocks, brand.Preset("editorial"), overwrite)
}

// CreateDocumentWithBrand creates a brand-new .docx document at path styled with bk.
func (s *Store) CreateDocumentWithBrand(ctx context.Context, path, title, subtitle, meta string, blocks []docx.WriteBlock, bk brand.BrandKit, overwrite bool) error {
	if !strings.EqualFold(filepath.Ext(path), ".docx") {
		return fmt.Errorf("can only create .docx documents, not %s", filepath.Base(path))
	}
	mu, _ := s.edits.LoadOrStore(key(path), &sync.Mutex{})
	mu.(*sync.Mutex).Lock()
	defer mu.(*sync.Mutex).Unlock()
	defer s.cache.evict(path)
	if !overwrite && Exists(path) {
		return fmt.Errorf("%s already exists; pass overwrite=true to replace it", path)
	}
	s.cache.evict(path)
	return docx.CreateWithBrand(path, title, subtitle, meta, blocks, bk)
}
