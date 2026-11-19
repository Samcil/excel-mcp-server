//go:build !windows

package main

import "office-mcp/internal/store"

// excelAutomation is replaced on Windows once the Excel COM backend lands.
func excelAutomation() store.Automation { return nil }

// powerPointAutomation is nil off Windows: there is no PowerPoint to drive.
func powerPointAutomation() store.PowerPoint { return nil }
