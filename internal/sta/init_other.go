//go:build !windows

package sta

func initThread() (func(), error) { return func() {}, nil }
