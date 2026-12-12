//go:build nativeui

package main

import (
	"fmt"
	"os"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/gen2brain/iup-go/iup"
	"github.com/xuri/excelize/v2"
)

// Cocoa requires the UI loop on the initial OS thread.
func TestMain(m *testing.M) {
	if err := exerciseUI(); err != nil {
		fmt.Fprintln(os.Stderr, err)
		os.Exit(1)
	}
	os.Exit(m.Run())
}

func exerciseUI() error {
	dir, err := os.MkdirTemp("", "ttt-smoke")
	if err != nil {
		return err
	}
	defer os.RemoveAll(dir)
	excel := filepath.Join(dir, "TtT_ClearSheet.xlsx")
	csv := filepath.Join(dir, "記録.csv")
	book := excelize.NewFile()
	defer book.Close()
	for cell, value := range map[string]string{"B2": "Title", "I2": "S", "J2": "E", "K2": "U", "L2": "M", "M2": "C", "B3": "テスト"} {
		if err := book.SetCellStr("Sheet1", cell, value); err != nil {
			return err
		}
	}
	if err := book.SaveAs(excel); err != nil {
		return err
	}
	if err := os.WriteFile(csv, []byte("title,difficulty,highScore,FCCount,APCount\nテスト,STANDARD,500000,0,0\n未登録,CONNECT,1,0,0\n"), 0600); err != nil {
		return err
	}
	if iup.Open() != iup.NOERROR {
		return fmt.Errorf("opening GUI failed")
	}
	defer iup.Close()
	f := newForm(dir)
	if iup.ShowXY(f.window, iup.CENTER, iup.CENTER) == iup.ERROR {
		return fmt.Errorf("showing window failed")
	}
	fmt.Println("Native GUI driver:", iup.GetGlobal("DRIVER"))
	timeout := time.Now().Add(20 * time.Second)
	timer := iup.Timer().SetAttribute("TIME", 100)
	defer timer.Destroy()
	stage := 0
	timer.On(iup.TimerActionCB, func(iup.Ihandle) int {
		if time.Now().After(timeout) {
			return iup.CLOSE
		}
		if f.busy {
			return iup.DEFAULT
		}
		switch stage {
		case 0:
			f.setPaths("", "")
			if f.start.GetBool("ACTIVE") {
				return iup.CLOSE
			}
			f.loadDefaults()
			if !f.start.GetBool("ACTIVE") || f.csv.GetAttribute("VALUE") != csv {
				return iup.CLOSE
			}
			f.run()
		case 1:
			if f.status.GetAttribute("TITLE") != "1 譜面を更新しました" || !strings.Contains(f.details.GetAttribute("VALUE"), "未登録") {
				return iup.CLOSE
			}
			f.run()
		case 2:
			if f.status.GetAttribute("TITLE") != "更新対象はありませんでした" {
				return iup.CLOSE
			}
			f.setPaths(excel, csv+".missing")
			f.run()
		case 3:
			if f.status.GetAttribute("TITLE") == "保存できませんでした" {
				stage++
			}
			return iup.CLOSE
		}
		stage++
		return iup.DEFAULT
	})
	timer.SetBool("RUN", true)
	iup.MainLoop()
	if stage != 4 {
		return fmt.Errorf("native UI failed at step %d: %s %s", stage, f.status.GetAttribute("TITLE"), f.details.GetAttribute("VALUE"))
	}
	saved, err := excelize.OpenFile(excel)
	if err != nil {
		return err
	}
	defer saved.Close()
	if got, err := saved.GetCellValue("Sheet1", "I3"); err != nil || got != "CL" {
		return fmt.Errorf("saved result %q: %v", got, err)
	}
	fmt.Println("Native GUI reset, defaults, import, repeat and error handling passed")
	return nil
}
