package main

import (
	"os"
	"path/filepath"
	"testing"

	"fyne.io/fyne/v2/test"
)

func TestPortableDefaults(t *testing.T) {
	a := test.NewApp()
	defer a.Quit()
	w := a.NewWindow("Test")
	defer w.Close()
	dir := t.TempDir()
	for _, file := range []string{"TtT_ClearSheet.xlsx", "a.CSV", "b.csv"} {
		if err := os.WriteFile(filepath.Join(dir, file), nil, 0600); err != nil {
			t.Fatal(err)
		}
	}
	f := setup(w, dir)
	if f.start.Disabled() || f.csv.Text != filepath.Join(dir, "a.CSV") {
		t.Fatal("defaults")
	}
	test.Tap(f.reset)
	if !f.start.Disabled() || f.excel.Text != "" || f.csv.Text != "" {
		t.Fatal("reset")
	}
	test.Tap(f.defaults)
	if f.start.Disabled() || f.excel.Text != filepath.Join(dir, "TtT_ClearSheet.xlsx") {
		t.Fatal("reload")
	}
	for _, exe := range []string{"TtT_ScoreInput.exe", "TtT_ScoreInput.app/Contents/MacOS/TtT_ScoreInput"} {
		if appDir(filepath.Join(dir, exe)) != dir {
			t.Fatal(exe)
		}
	}
}
