package ooxml

// vba_extractor.go — pure-Go VBA source extraction from an xlsm/xlsb/xls file
// (or from a raw vbaProject.bin byte slice).
//
// The algorithm mirrors what olevba does:
//  1. Extract vbaProject.bin from the ZIP (for xlsm/xlsx-family files).
//  2. Open the CFB/OLE2 container with mscfb.
//  3. Walk entries: find "VBA/<ModuleName>" streams.
//  4. For each module stream, locate the compressed source code at the offset
//     stored in the VBA directory stream, then decompress using the MS-OVBA
//     compression algorithm (RFC: [MS-OVBA] §2.4).
//  5. Decode the bytes as Windows-1252 and return.

import (
	"archive/zip"
	"bytes"
	"encoding/binary"
	"fmt"
	"io"
	"strings"
	"unicode/utf16"

	"github.com/richardlehane/mscfb"
	"golang.org/x/text/encoding/charmap"
)

// vbaIn extracts VBA source from a zip-based workbook (.xlsm, .xlsb).
func vbaIn(files map[string]*zip.File) (map[string]string, error) {
	f, ok := files["xl/vbaProject.bin"]
	if !ok {
		return nil, ErrNoVBA
	}
	rc, err := f.Open()
	if err != nil {
		return nil, fmt.Errorf("open vbaProject.bin: %w", err)
	}
	defer rc.Close()
	data, err := io.ReadAll(rc)
	if err != nil {
		return nil, fmt.Errorf("read vbaProject.bin: %w", err)
	}
	return extractVBAFromCFB(bytes.NewReader(data))
}

// VBAFromCFB extracts VBA source from a legacy .xls file, which is itself a
// compound-file container.
func VBAFromCFB(data []byte) (map[string]string, error) {
	return extractVBAFromCFB(bytes.NewReader(data))
}

// extractVBAFromCFB parses a vbaProject.bin CFB stream and returns the VBA modules.
func extractVBAFromCFB(r *bytes.Reader) (map[string]string, error) {
	doc, err := mscfb.New(r)
	if err != nil {
		return nil, fmt.Errorf("cannot parse vbaProject.bin as CFB: %w", err)
	}

	// Collect all CFB streams keyed by their full path (case-normalised).
	streams := make(map[string][]byte)
	for entry, err := doc.Next(); err == nil; entry, err = doc.Next() {
		if entry.Size == 0 {
			continue
		}
		data, err := io.ReadAll(entry)
		if err != nil {
			continue
		}
		// Build path: join Name segments. mscfb exposes Path as []string.
		parts := append(entry.Path, entry.Name)
		key := strings.ToLower(strings.Join(parts, "/"))
		streams[key] = data
	}

	// Find the VBA "dir" stream (always at VBA/dir).
	dirData, ok := streams["vba/dir"]
	if !ok {
		return nil, fmt.Errorf("VBA/dir stream not found in vbaProject.bin")
	}

	// The dir stream is MS-OVBA compressed.
	dirDecomp, err := ovbaDecompress(dirData)
	if err != nil {
		return nil, fmt.Errorf("cannot decompress VBA/dir: %w", err)
	}

	// Parse the dir stream to get module names and their code offsets.
	modules, err := parseDirStream(dirDecomp)
	if err != nil {
		return nil, fmt.Errorf("cannot parse VBA/dir: %w", err)
	}

	result := make(map[string]string, len(modules))
	for _, mod := range modules {
		key := strings.ToLower("vba/" + mod.streamName)
		streamData, ok := streams[key]
		if !ok {
			continue
		}
		if int(mod.textOffset) >= len(streamData) {
			continue
		}
		compressed := streamData[mod.textOffset:]
		src, err := ovbaDecompress(compressed)
		if err != nil {
			continue
		}
		// Decode Windows-1252 → UTF-8
		decoded, err := charmap.Windows1252.NewDecoder().Bytes(src)
		if err != nil {
			decoded = src // fall back to raw bytes if decode fails
		}
		code := strings.TrimRight(string(decoded), "\r\n\x00")
		if code != "" {
			result[mod.name] = code
		}
	}
	return result, nil
}

// vbaModule holds minimal info parsed from the VBA dir stream.
type vbaModule struct {
	name       string // display name (MODULENAME record)
	streamName string // stream name (MODULESTREAMNAMERECORD)
	textOffset uint32 // MODULEOFFSET: byte offset into the stream where compressed src starts
}

// parseDirStream parses the decompressed VBA dir stream and extracts module metadata.
// Reference: [MS-OVBA] §2.3.4.2
//
// This implementation mirrors olevba's VBA_Project.__init__ + parse_modules approach:
// the PROJECT-level header records are read with FIXED byte counts per record type
// (the size field values can be wrong in some files, so we ignore them for fixed-size
// records).  Module-level records DO use the (id, size, data) variable-length format.
func parseDirStream(data []byte) ([]vbaModule, error) {
	r := bytes.NewReader(data)

	readU16 := func() (uint16, error) {
		var v uint16
		return v, binary.Read(r, binary.LittleEndian, &v)
	}
	readU32 := func() (uint32, error) {
		var v uint32
		return v, binary.Read(r, binary.LittleEndian, &v)
	}
	skipBytes := func(n uint32) error {
		_, err := r.Seek(int64(n), io.SeekCurrent)
		return err
	}
	readBytes := func(n uint32) ([]byte, error) {
		b := make([]byte, n)
		_, err := io.ReadFull(r, b)
		return b, err
	}

	// ── PROJECTSYSKIND (0x0001): id(2) + size(4) + value(4) ─────────────────
	if _, err := readU16(); err != nil { // id — expect 0x0001
		return nil, fmt.Errorf("parseDirStream: reading SYSKIND id: %w", err)
	}
	if _, err := readU32(); err != nil { // size — expect 4
		return nil, fmt.Errorf("parseDirStream: reading SYSKIND size: %w", err)
	}
	if _, err := readU32(); err != nil { // value
		return nil, fmt.Errorf("parseDirStream: reading SYSKIND value: %w", err)
	}

	// ── Optional PROJECTCOMPATVERSION (0x004A) then PROJECTLCID (0x0002) ────
	nextID, err := readU16()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading id after SYSKIND: %w", err)
	}
	if nextID == 0x004A { // PROJECTCOMPATVERSION: size(4) + value(4)
		if _, err := readU32(); err != nil { // size (may be 0 in some files — ignore)
			return nil, fmt.Errorf("parseDirStream: reading COMPATVERSION size: %w", err)
		}
		if _, err := readU32(); err != nil { // compat version value
			return nil, fmt.Errorf("parseDirStream: reading COMPATVERSION value: %w", err)
		}
		nextID, err = readU16() // now read PROJECTLCID id
		if err != nil {
			return nil, fmt.Errorf("parseDirStream: reading LCID id: %w", err)
		}
	}
	// nextID should be 0x0002 PROJECTLCID
	if _, err := readU32(); err != nil { // size
		return nil, fmt.Errorf("parseDirStream: reading LCID size: %w", err)
	}
	if _, err := readU32(); err != nil { // lcid value
		return nil, fmt.Errorf("parseDirStream: reading LCID value: %w", err)
	}

	// ── PROJECTLCIDINVOKE (0x0014): id(2) + size(4) + value(4) ─────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading LCIDINVOKE id: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading LCIDINVOKE size: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading LCIDINVOKE value: %w", err)
	}

	// ── PROJECTCODEPAGE (0x0003): id(2) + size(4) + value(2) ───────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading CODEPAGE id: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading CODEPAGE size: %w", err)
	}
	if _, err := readU16(); err != nil { // code page (2 bytes)
		return nil, fmt.Errorf("parseDirStream: reading CODEPAGE value: %w", err)
	}

	// ── PROJECTNAME (0x0004): id(2) + size(4) + name[size] ─────────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading NAME id: %w", err)
	}
	nameSize, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading NAME size: %w", err)
	}
	if err := skipBytes(nameSize); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping NAME bytes: %w", err)
	}

	// ── PROJECTDOCSTRING (0x0005) + Unicode (0x0040) ────────────────────────
	// MBCS part
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading DOCSTRING id: %w", err)
	}
	docSize, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading DOCSTRING size: %w", err)
	}
	if err := skipBytes(docSize); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping DOCSTRING bytes: %w", err)
	}
	// Unicode reserved id (0x0040) + size + data
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading DOCSTRING reserved id: %w", err)
	}
	docUSize, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading DOCSTRING unicode size: %w", err)
	}
	if err := skipBytes(docUSize); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping DOCSTRING unicode bytes: %w", err)
	}

	// ── PROJECTHELPFILEPATH (0x0006) + second part (0x003D) ─────────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPFILEPATH id: %w", err)
	}
	hfpSize, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPFILEPATH size: %w", err)
	}
	if err := skipBytes(hfpSize); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping HELPFILEPATH bytes: %w", err)
	}
	// second part id (0x003D) + size + data
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPFILEPATH2 id: %w", err)
	}
	hfp2Size, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPFILEPATH2 size: %w", err)
	}
	if err := skipBytes(hfp2Size); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping HELPFILEPATH2 bytes: %w", err)
	}

	// ── PROJECTHELPCONTEXT (0x0007): id(2) + size(4) + value(4) ────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPCONTEXT id: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPCONTEXT size: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading HELPCONTEXT value: %w", err)
	}

	// ── PROJECTLIBFLAGS (0x0008): id(2) + size(4) + value(4) ───────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading LIBFLAGS id: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading LIBFLAGS size: %w", err)
	}
	if _, err := readU32(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading LIBFLAGS value: %w", err)
	}

	// ── PROJECTVERSION (0x0009): id(2) + size(4) + major(4) + minor(2) ─────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading VERSION id: %w", err)
	}
	if _, err := readU32(); err != nil { // size (always 4, but we read the 4+2 below)
		return nil, fmt.Errorf("parseDirStream: reading VERSION size: %w", err)
	}
	if _, err := readU32(); err != nil { // major version (4 bytes)
		return nil, fmt.Errorf("parseDirStream: reading VERSION major: %w", err)
	}
	if _, err := readU16(); err != nil { // minor version (2 bytes)
		return nil, fmt.Errorf("parseDirStream: reading VERSION minor: %w", err)
	}

	// ── PROJECTCONSTANTS (0x000C) + Unicode (0x003C) ────────────────────────
	if _, err := readU16(); err != nil {
		return nil, fmt.Errorf("parseDirStream: reading CONSTANTS id: %w", err)
	}
	constSize, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading CONSTANTS size: %w", err)
	}
	if err := skipBytes(constSize); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping CONSTANTS bytes: %w", err)
	}
	if _, err := readU16(); err != nil { // 0x003C reserved id
		return nil, fmt.Errorf("parseDirStream: reading CONSTANTS reserved id: %w", err)
	}
	constUSize, err := readU32()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading CONSTANTS unicode size: %w", err)
	}
	if err := skipBytes(constUSize); err != nil {
		return nil, fmt.Errorf("parseDirStream: skipping CONSTANTS unicode bytes: %w", err)
	}

	// ── PROJECTREFERENCES: loop of variable-length reference records ─────────
	// Reference records have ids 0x000D (REFERENCEREGISTERED), 0x000E (REFERENCEPROJECT),
	// 0x0016 (REFERENCENAME), 0x002F (REFERENCECONTROL), 0x0033 (REFERENCEORIGINAL).
	// We use the generic (id, size, skip) loop until we see 0x000F (PROJECTMODULES).
	for {
		id, err := readU16()
		if err != nil {
			return nil, fmt.Errorf("parseDirStream: reading reference/modules id: %w", err)
		}
		if id == 0x000F {
			// PROJECTMODULES — stop scanning references; parse_modules takes over
			break
		}
		// Some reference records contain nested records with their own size fields.
		// The safe approach: read the outer size and skip that many bytes.
		// Special case: REFERENCENAME (0x0016) has a two-part structure (MBCS + Unicode 0x003E).
		// We rely on the generic skip for all reference record types here.
		size, err := readU32()
		if err != nil {
			return nil, fmt.Errorf("parseDirStream: reading reference size (id=0x%04X): %w", id, err)
		}
		if err := skipBytes(size); err != nil {
			return nil, fmt.Errorf("parseDirStream: skipping reference data (id=0x%04X): %w", id, err)
		}
	}
	// id == 0x000F has been consumed; dir_stream is now positioned just after it.

	// ── PROJECTMODULES section ───────────────────────────────────────────────
	// size (4 bytes, should be 2), count (2 bytes)
	if _, err := readU32(); err != nil { // PROJECTMODULES_Size
		return nil, fmt.Errorf("parseDirStream: reading PROJECTMODULES size: %w", err)
	}
	modulesCount, err := readU16()
	if err != nil {
		return nil, fmt.Errorf("parseDirStream: reading modules count: %w", err)
	}

	// PROJECTCOOKIE (0x0013): id(2) + size(4) + cookie(2)
	if _, err := readU16(); err != nil { // id 0x0013
		return nil, fmt.Errorf("parseDirStream: reading PROJECTCOOKIE id: %w", err)
	}
	if _, err := readU32(); err != nil { // size (should be 2)
		return nil, fmt.Errorf("parseDirStream: reading PROJECTCOOKIE size: %w", err)
	}
	if _, err := readU16(); err != nil { // cookie value
		return nil, fmt.Errorf("parseDirStream: reading PROJECTCOOKIE value: %w", err)
	}

	// ── Parse each module using generic (id, size, data) records ────────────
	// Module-level records have correct size fields (unlike the header above).
	modules := make([]vbaModule, 0, modulesCount)
	for i := 0; i < int(modulesCount); i++ {
		var mod vbaModule
		for {
			id, err := readU16()
			if err != nil {
				goto done
			}
			size, err := readU32()
			if err != nil {
				goto done
			}

			switch id {
			case 0x0019: // MODULENAME (MBCS)
				b, err := readBytes(size)
				if err != nil {
					goto done
				}
				mod.name = string(b)
				if mod.streamName == "" {
					mod.streamName = string(b)
				}

			case 0x001A: // MODULENAMEUNICODE
				b, err := readBytes(size)
				if err != nil {
					goto done
				}
				// Only use the Unicode name if it looks like valid UTF-16 LE:
				// every other byte (high byte of each uint16) must be 0x00 for
				// pure ASCII names, or the decoded result must differ from the
				// MBCS name.  If it decodes to garbage (CJK, etc.) keep the MBCS.
				if len(b) >= 2 && len(b)%2 == 0 {
					u16 := make([]uint16, len(b)/2)
					for j := range u16 {
						u16[j] = binary.LittleEndian.Uint16(b[j*2:])
					}
					runes := utf16.Decode(u16)
					s := string(runes)
					// Accept only if every rune is a printable ASCII / common
					// identifier character (letters, digits, underscore).
					allASCII := len(s) > 0
					for _, r := range s {
						if r > 127 {
							allASCII = false
							break
						}
					}
					if allASCII && s != "" {
						mod.name = s
					}
				}

			case 0x001F: // MODULESTREAMNAME (MBCS)
				b, err := readBytes(size)
				if err != nil {
					goto done
				}
				mod.streamName = string(b)

			case 0x0031: // MODULEOFFSET
				b, err := readBytes(size)
				if err != nil {
					goto done
				}
				if len(b) >= 4 {
					mod.textOffset = binary.LittleEndian.Uint32(b)
				}

			case 0x002B: // MODULETERM — end of this module
				if mod.name != "" {
					modules = append(modules, mod)
				}
				goto nextModule

			default:
				if _, err := readBytes(size); err != nil {
					goto done
				}
			}
		}
	nextModule:
	}
done:
	return modules, nil
}

// ovbaDecompress implements the MS-OVBA decompression algorithm ([MS-OVBA] §2.4).
// It processes CompressedChunks, each with a 2-byte header and up to 4096 bytes
// of decompressed output. Copy tokens are relative to the start of each chunk.
func ovbaDecompress(data []byte) ([]byte, error) {
	if len(data) == 0 {
		return nil, fmt.Errorf("empty data")
	}
	if data[0] != 0x01 {
		return data, nil // not MS-OVBA compressed (signature byte missing)
	}

	var out []byte
	i := 1 // skip signature byte

	for i+1 < len(data) {
		// Read 2-byte CompressedChunkHeader
		hdr := uint16(data[i]) | uint16(data[i+1])<<8
		i += 2

		// Per [MS-OVBA] §2.4.1: CompressedChunkSize (bits 0-11) = total chunk bytes - 3.
		// After consuming the 2-byte header, the remaining compressed data is
		// (CompressedChunkSize + 3 - 2) = CompressedChunkSize + 1 bytes.
		chunkSize := int(hdr&0x0FFF) + 1
		isCompressed := (hdr>>15)&1 == 1 // bit 15: 1=compressed, 0=raw
		chunkStart := len(out)           // decompressed position at chunk start

		chunkEnd := i + chunkSize
		if chunkEnd > len(data) {
			chunkEnd = len(data)
		}

		if !isCompressed {
			// Raw chunk: always 4096 bytes of literal data
			raw := chunkEnd - i
			if raw > 4096 {
				raw = 4096
			}
			out = append(out, data[i:i+raw]...)
			i = chunkEnd
			continue
		}

		// Compressed chunk: process flag bytes + literal/copy tokens
		for i < chunkEnd {
			flagByte := data[i]
			i++

			for bit := 0; bit < 8 && i < chunkEnd; bit++ {
				if (flagByte>>uint(bit))&1 == 0 {
					// Literal byte
					out = append(out, data[i])
					i++
				} else {
					// Copy token (2 bytes LE)
					if i+1 >= chunkEnd {
						i = chunkEnd
						break
					}
					token := uint16(data[i]) | uint16(data[i+1])<<8
					i += 2

					// Field widths depend on how many bytes have been
					// decompressed in THIS chunk so far.
					decompressedInChunk := len(out) - chunkStart
					lengthMask, bitCount := copyTokenFields(decompressedInChunk)

					// lengthMask covers the LOW (16-bitCount) bits → length field.
					// The offset field occupies the TOP bitCount bits.
					// Offset extraction: mask off low bits, then shift right by (16-bitCount).
					// e.g. bitCount=4 → offset in bits 12-15 → shift right by 12.
					length := int(token&lengthMask) + 3
					offsetMask := uint16(^lengthMask)
					offset := int((token&offsetMask)>>(16-bitCount)) + 1

					for k := 0; k < length; k++ {
						srcIdx := len(out) - offset
						if srcIdx < 0 || srcIdx >= len(out) {
							out = append(out, 0)
						} else {
							out = append(out, out[srcIdx])
						}
					}
				}
			}
		}
		i = chunkEnd
	}
	return out, nil
}

// copyTokenFields returns the length field mask and the number of length bits
// for a copy token, given how many bytes have been decompressed in the current
// chunk so far.  ([MS-OVBA] §2.4.1.3.6 CopyToken Help)
func copyTokenFields(decompressedInChunk int) (lengthMask uint16, lengthBits uint16) {
	// lengthMask masks the LOW bits (length field).
	// lengthBits is the shift to extract the HIGH bits (offset field).
	// As more bytes are decompressed in the chunk, more offset bits are needed.
	if decompressedInChunk <= 16 {
		return 0x0FFF, 4 // 12 length bits, 4 offset bits
	} else if decompressedInChunk <= 32 {
		return 0x07FF, 5
	} else if decompressedInChunk <= 64 {
		return 0x03FF, 6
	} else if decompressedInChunk <= 128 {
		return 0x01FF, 7
	} else if decompressedInChunk <= 256 {
		return 0x00FF, 8
	} else if decompressedInChunk <= 512 {
		return 0x007F, 9
	} else if decompressedInChunk <= 1024 {
		return 0x003F, 10
	} else if decompressedInChunk <= 2048 {
		return 0x001F, 11
	}
	return 0x000F, 12 // 4 length bits, 12 offset bits (max chunk 4096)
}
