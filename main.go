package main

import (
	"fmt"
	"log"
	"os"
	"os/exec"
	"path/filepath"
	"runtime"
	"strings"

	"github.com/gen2brain/iup-go/iup"
	"github.com/ryuya0124/TtT_ScoreInput/internal/score"
)

func main() {
	exe, err := os.Executable()
	if err != nil {
		log.Fatal(err)
	}
	if iup.Open() != iup.NOERROR {
		log.Fatal("GUIを初期化できません")
	}
	defer iup.Close()
	f := newForm(appDir(exe))
	if iup.ShowXY(f.window, iup.CENTER, iup.CENTER) == iup.ERROR {
		log.Fatal("ウィンドウを表示できません")
	}
	iup.MainLoop()
}

func appDir(exe string) string {
	dir := filepath.Dir(exe)
	contents := filepath.Dir(dir)
	bundle := filepath.Dir(contents)
	if filepath.Base(dir) == "MacOS" && filepath.Base(contents) == "Contents" && filepath.Ext(bundle) == ".app" {
		return filepath.Dir(bundle)
	}
	return dir
}

func defaults(dir string) (string, string, error) {
	entries, err := os.ReadDir(dir)
	if err != nil {
		return "", "", err
	}
	var excel, csv string
	for _, entry := range entries {
		if entry.IsDir() {
			continue
		}
		name := entry.Name()
		if strings.EqualFold(name, "TtT_ClearSheet.xlsx") {
			excel = filepath.Join(dir, name)
		}
		if csv == "" && strings.EqualFold(filepath.Ext(name), ".csv") {
			csv = filepath.Join(dir, name)
		}
	}
	return excel, csv, nil
}

type form struct {
	dir                                                  string
	window, controls, excel, csv, start, status, details iup.Ihandle
	busy                                                 bool
}

func button(title string, fn func()) iup.Ihandle {
	return iup.Button(title).On(iup.ActionCB, func(iup.Ihandle) int { fn(); return iup.DEFAULT })
}

func row(label string, field, action iup.Ihandle) iup.Ihandle {
	return iup.Hbox(
		iup.Label(label).SetAttribute("SIZE", "68x"),
		field,
		action.SetAttribute("SIZE", "78x"),
	).SetAttributes("ALIGNMENT=ACENTER,GAP=10")
}

func newForm(dir string) *form {
	f := &form{dir: dir}
	field := func() iup.Ihandle {
		return iup.Text().SetAttributes("EXPAND=HORIZONTAL,VISIBLECOLUMNS=50").On(iup.ValueChangedCB, func(iup.Ihandle) int {
			f.changed()
			return iup.DEFAULT
		})
	}
	f.excel, f.csv = field(), field()
	f.start = button("処理を開始", f.run).SetAttribute("SIZE", "78x")
	f.status = iup.Label("選択中のファイル").SetAttribute("EXPAND", "HORIZONTAL")
	f.details = iup.Text().SetAttributes("MULTILINE=YES,READONLY=YES,WORDWRAP=YES,EXPAND=YES,VISIBLELINES=5,SCROLLBAR=VERTICAL")
	location := iup.Text().SetAttributes("READONLY=YES,EXPAND=HORIZONTAL,VISIBLECOLUMNS=50").SetAttribute("VALUE", dir)
	actions := iup.Hbox(button("デフォルトに設定", f.loadDefaults), button("パスをリセット", func() { f.setPaths("", "") }),
		iup.Fill(), f.start).SetAttributes("GAP=8,ALIGNMENT=ACENTER")
	f.controls = iup.Vbox(
		iup.Label("テトテコネクトのスコアを取り込みます。ファイルのドラッグ＆ドロップも使えます。"),
		row("アプリの場所", location, button("フォルダを開く", f.openFolder)),
		row("Excel 保存先", f.excel, button("参照…", func() { f.browse(f.excel, ".xlsx") })),
		row("CSV 入力元", f.csv, button("参照…", func() { f.browse(f.csv, ".csv") })),
		iup.Label("Excel を上書き保存します。現在の記録を上回った譜面だけを更新します。"),
		actions,
	).SetAttribute("GAP", 12)
	footer := iup.Hbox(f.status, iup.Fill(), iup.Link("https://x.com/_ryuya_0124", "@_ryuya_0124")).SetAttribute("ALIGNMENT", "ACENTER")
	body := iup.Vbox(f.controls, iup.Label("").SetAttribute("SEPARATOR", "HORIZONTAL"), footer, f.details).SetAttributes("NMARGIN=20x18,NGAP=12")
	f.window = iup.Dialog(body).SetAttributes("TITLE=TtT_ScoreInput,DROPFILESTARGET=YES,SHRINK=NO")
	f.window.On(iup.DropFilesCB, func(_ iup.Ihandle, path string, _, _, _ int) int {
		if !f.busy {
			switch strings.ToLower(filepath.Ext(path)) {
			case ".xlsx":
				f.excel.SetAttribute("VALUE", path)
			case ".csv":
				f.csv.SetAttribute("VALUE", path)
			}
			f.changed()
		}
		return iup.DEFAULT
	})
	f.window.On(iup.CloseCB, func(iup.Ihandle) int {
		if f.busy {
			return iup.IGNORE
		}
		return iup.CLOSE
	})
	f.window.On(iup.PostMessageCB, func(_ iup.Ihandle, _ string, _ int, data any) int {
		result := data.(report)
		f.busy = false
		f.controls.SetBool("ACTIVE", true)
		f.status.SetAttribute("TITLE", result.title)
		f.details.SetAttribute("VALUE", result.details)
		return iup.DEFAULT
	})
	f.loadDefaults()
	return f
}

func (f *form) changed() {
	excel, csv := f.excel.GetAttribute("VALUE"), f.csv.GetAttribute("VALUE")
	f.start.SetBool("ACTIVE", excel != "" && csv != "")
	f.status.SetAttribute("TITLE", "選択中のファイル")
	name := func(path string) string {
		if path == "" {
			return "未選択"
		}
		return filepath.Base(path)
	}
	f.details.SetAttribute("VALUE", fmt.Sprintf("Excel   %s\nCSV     %s", name(excel), name(csv)))
}

func (f *form) setPaths(excel, csv string) {
	f.excel.SetAttribute("VALUE", excel)
	f.csv.SetAttribute("VALUE", csv)
	f.changed()
}

func (f *form) loadDefaults() {
	excel, csv, err := defaults(f.dir)
	f.setPaths(excel, csv)
	if err != nil {
		f.details.SetAttribute("VALUE", err.Error())
	}
}

func (f *form) openFolder() {
	program := "xdg-open"
	switch runtime.GOOS {
	case "darwin":
		program = "open"
	case "windows":
		program = "explorer.exe"
	}
	cmd := exec.Command(program, f.dir)
	if err := cmd.Start(); err != nil {
		iup.MessageError(f.window, err.Error())
		return
	}
	go cmd.Wait()
}

func (f *form) browse(field iup.Ihandle, ext string) {
	picker := iup.FileDlg()
	defer picker.Destroy()
	picker.SetAttributeHandle("PARENTDIALOG", f.window)
	picker.SetAttributes("DIALOGTYPE=OPEN,ALLOWNEW=NO,NOCHANGEDIR=YES")
	picker.SetAttribute("TITLE", ext+" ファイルを選択")
	picker.SetAttribute("FILTER", "*"+ext)
	if current := field.GetAttribute("VALUE"); current != "" {
		picker.SetAttribute("DIRECTORY", filepath.Dir(current))
	}
	if iup.Popup(picker, iup.CENTERPARENT, iup.CENTERPARENT) != iup.ERROR && picker.GetInt("STATUS") == 0 {
		if path := picker.GetAttribute("VALUE"); path != "" {
			field.SetAttribute("VALUE", path)
			f.changed()
		}
	}
}

type report struct{ title, details string }

func process(excel, csv string) report {
	result, err := score.Update(excel, csv)
	if err != nil {
		return report{"保存できませんでした", err.Error()}
	}
	summary := fmt.Sprintf("%d 譜面を更新しました", result.Updated)
	if result.Updated == 0 {
		summary = "更新対象はありませんでした"
	}
	details := excel
	if result.Skipped > 0 {
		details += fmt.Sprintf("\n対象外の難易度を %d 行スキップしました。", result.Skipped)
	}
	if len(result.Missing) > 0 {
		details += fmt.Sprintf("\n\nExcel に見つからなかった楽曲（%d 曲）\n%s", len(result.Missing), strings.Join(result.Missing, "\n"))
	}
	return report{summary, details}
}

func (f *form) run() {
	if f.busy {
		return
	}
	f.busy = true
	excel, csv := f.excel.GetAttribute("VALUE"), f.csv.GetAttribute("VALUE")
	f.controls.SetBool("ACTIVE", false)
	f.status.SetAttribute("TITLE", "処理中…")
	f.details.SetAttribute("VALUE", "")
	go func() { iup.PostMessage(f.window, "result", 0, process(excel, csv)) }()
}
