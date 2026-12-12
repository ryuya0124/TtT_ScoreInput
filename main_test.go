package main

import (
	"os"
	"path/filepath"
	"testing"
)

func TestPortableDefaults(t *testing.T) {
	dir := t.TempDir()
	for _, file := range []string{"TtT_ClearSheet.xlsx", "a.CSV", "b.csv"} {
		if err := os.WriteFile(filepath.Join(dir, file), nil, 0600); err != nil {
			t.Fatal(err)
		}
	}
	x, c, err := defaults(dir)
	if err != nil || c != filepath.Join(dir, "a.CSV") || x != filepath.Join(dir, "TtT_ClearSheet.xlsx") {
		t.Fatal(x, c, err)
	}
	for _, exe := range []string{"TtT_ScoreInput.exe", "TtT_ScoreInput.app/Contents/MacOS/TtT_ScoreInput"} {
		if appDir(filepath.Join(dir, exe)) != dir {
			t.Fatal(exe)
		}
	}
}

func TestReportError(t *testing.T) {
	if r := process("", ""); r.title != "保存できませんでした" || r.details == "" {
		t.Fatal(r)
	}
}
