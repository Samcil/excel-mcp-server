//go:build windows

package sta

import (
	"fmt"

	ole "github.com/go-ole/go-ole"
)

func initThread() (func(), error) {
	if err := ole.CoInitializeEx(0, ole.COINIT_APARTMENTTHREADED); err != nil {
		// S_FALSE (already initialised on this thread) is reported as an error by
		// go-ole but is harmless; anything else means COM is unusable here.
		var oleErr *ole.OleError
		if !asOleError(err, &oleErr) || oleErr.Code() != 1 {
			return nil, fmt.Errorf("sta: CoInitializeEx: %w", err)
		}
	}
	return ole.CoUninitialize, nil
}

func asOleError(err error, target **ole.OleError) bool {
	e, ok := err.(*ole.OleError)
	if ok {
		*target = e
	}
	return ok
}
