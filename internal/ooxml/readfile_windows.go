//go:build windows

package ooxml

// ReadFileShared opens a file on Windows with FILE_SHARE_READ|FILE_SHARE_WRITE|FILE_SHARE_DELETE
// so that files held open by other processes (e.g. Excel, OneDrive sync) can still be read.
import (
	"os"
	"syscall"
	"unsafe"
)

var kernel32 = syscall.NewLazyDLL("kernel32.dll")
var procGetFileSizeEx = kernel32.NewProc("GetFileSizeEx")

// ReadFileShared reads an entire file using Windows CreateFile with full sharing flags.
// This succeeds even when another process (e.g. Excel or the OneDrive sync client)
// holds an exclusive/write lock on the file.
func ReadFileShared(path string) ([]byte, error) {
	pathPtr, err := syscall.UTF16PtrFromString(path)
	if err != nil {
		return nil, err
	}

	handle, err := syscall.CreateFile(
		pathPtr,
		syscall.GENERIC_READ,
		syscall.FILE_SHARE_READ|syscall.FILE_SHARE_WRITE|syscall.FILE_SHARE_DELETE,
		nil,
		syscall.OPEN_EXISTING,
		syscall.FILE_ATTRIBUTE_NORMAL,
		0,
	)
	if err != nil {
		return nil, &os.PathError{Op: "open", Path: path, Err: err}
	}
	defer syscall.CloseHandle(handle)

	// Get file size directly from the handle via GetFileSizeEx.
	var size int64
	ret, _, callErr := procGetFileSizeEx.Call(uintptr(handle), uintptr(unsafe.Pointer(&size)))
	if ret == 0 {
		return nil, &os.PathError{Op: "GetFileSizeEx", Path: path, Err: callErr}
	}

	buf := make([]byte, size)
	var totalRead uint32
	for int64(totalRead) < size {
		var n uint32
		chunk := buf[totalRead:]
		if len(chunk) > 1<<20 { // read in 1 MB chunks
			chunk = chunk[:1<<20]
		}
		err = syscall.ReadFile(handle, chunk, &n, nil)
		if err != nil {
			return nil, err
		}
		if n == 0 {
			break
		}
		totalRead += n
	}
	return buf[:totalRead], nil
}
