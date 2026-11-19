// Package pptcom drives Microsoft PowerPoint through COM automation, on
// Windows only. It renders slides to PNG with Slide.Export (no clipboard) and
// reads legacy binary .ppt decks, which the pure-Go reader in package pptx
// cannot parse, into the same pptx.Deck model.
//
// PowerPoint is a single-instance COM server: CreateObject hands back the
// user's running PowerPoint if there is one. So an App never quits a
// PowerPoint it did not start, and quits one it did start only once none of
// its presentations, nor any the user opened in it since, remain open.
// Every COM call runs on one shared sta.Worker thread.
package pptcom
