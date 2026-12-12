package main

import (
	"fmt"
	"net/url"
	"os"
	"path/filepath"
	"strings"

	"fyne.io/fyne/v2"
	"fyne.io/fyne/v2/app"
	"fyne.io/fyne/v2/container"
	"fyne.io/fyne/v2/dialog"
	"fyne.io/fyne/v2/layout"
	"fyne.io/fyne/v2/storage"
	"fyne.io/fyne/v2/theme"
	"fyne.io/fyne/v2/widget"

	"github.com/ryuya0124/TtT_ScoreInput/internal/score"
)

func main() {
	a := app.NewWithID("net.ryuya-dev.TtT-ScoreInput")
	window := a.NewWindow("TtT_ScoreInput")
	exe, err := os.Executable()
	if err != nil {
		dialog.ShowError(err, window)
	} else {
		setup(window, appDir(exe))
	}
	window.Resize(fyne.NewSize(720, 400))
	window.ShowAndRun()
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

type form struct {
	window                 fyne.Window
	dir                    string
	excel, csv             *widget.Entry
	start, reset, defaults *widget.Button
	status                 *widget.Label
	busy                   bool
}

func setup(w fyne.Window, dir string) *form {
	f := &form{window: w, dir: dir, excel: widget.NewEntry(), csv: widget.NewEntry(), status: widget.NewLabel("")}
	f.excel.SetPlaceHolder("TtT_ClearSheet.xlsx")
	f.csv.SetPlaceHolder("スコアの CSV ファイル")
	f.status.Wrapping = fyne.TextWrapBreak
	f.start = widget.NewButtonWithIcon("処理を開始", theme.DocumentSaveIcon(), f.run)
	f.start.Importance = widget.HighImportance
	f.defaults = widget.NewButtonWithIcon("デフォルトに設定", theme.ViewRefreshIcon(), f.loadDefaults)
	f.reset = widget.NewButton("パスをリセット", func() {
		f.excel.SetText("")
		f.csv.SetText("")
		f.status.SetText("")
	})
	changed := func(string) {
		f.status.SetText("")
		if f.excel.Text != "" && f.csv.Text != "" {
			f.start.Enable()
		} else {
			f.start.Disable()
		}
	}
	f.excel.OnChanged = changed
	f.csv.OnChanged = changed
	changed("")
	f.loadDefaults()
	w.SetOnDropped(func(_ fyne.Position, uris []fyne.URI) {
		if f.busy {
			return
		}
		for _, uri := range uris {
			if uri.Scheme() != "file" {
				continue
			}
			switch strings.ToLower(uri.Extension()) {
			case ".xlsx":
				setPath(f.excel, filepath.FromSlash(uri.Path()))
			case ".csv":
				setPath(f.csv, filepath.FromSlash(uri.Path()))
			}
		}
	})

	title := widget.NewLabelWithStyle("テトテコネクト  •  スコアの取り込み", fyne.TextAlignLeading, fyne.TextStyle{Bold: true})
	title.SizeName = theme.SizeNameSubHeadingText
	description := widget.NewLabel("ファイルを選択するか、この画面にドラッグ＆ドロップしてください。")
	open := widget.NewButtonWithIcon("フォルダを開く", theme.FolderOpenIcon(), func() {
		if err := fyne.CurrentApp().OpenURL(&url.URL{Scheme: "file", Path: filepath.ToSlash(dir)}); err != nil {
			dialog.ShowError(err, w)
		}
	})
	open.Importance = widget.LowImportance
	openDir := widget.NewLabel(dir)
	openDir.Truncation = fyne.TextTruncateEllipsis
	openDir.Selectable = true
	paths := container.New(layout.NewFormLayout(),
		widget.NewLabel("アプリの場所"), container.NewBorder(nil, nil, nil, open, openDir),
		widget.NewLabel("Excel  /  保存先"), f.picker(f.excel, ".xlsx"),
		widget.NewLabel("CSV  /  読み込み元"), f.picker(f.csv, ".csv"),
	)
	hint := widget.NewLabel("Excel を上書き保存します。現在の記録を上回った譜面だけを更新します。")
	hint.Wrapping = fyne.TextWrapBreak
	profile, _ := url.Parse("https://x.com/_ryuya_0124")
	controls := container.NewHBox(f.defaults, f.reset, layout.NewSpacer(), f.start)
	footer := container.NewBorder(nil, nil, nil, widget.NewHyperlink("@_ryuya_0124", profile), f.status)
	body := container.NewBorder(container.NewVBox(title, description, widget.NewSeparator(), paths),
		container.NewVBox(hint, controls, widget.NewSeparator(), footer), nil, nil)
	w.SetContent(container.NewPadded(container.NewPadded(body)))
	return f
}

func setPath(entry *widget.Entry, path string) {
	entry.SetText(path)
	entry.TypedKey(&fyne.KeyEvent{Name: fyne.KeyEnd})
}

func (f *form) loadDefaults() {
	f.excel.SetText("")
	f.csv.SetText("")
	entries, err := os.ReadDir(f.dir)
	if err != nil {
		f.status.SetText("アプリのフォルダを開けません")
		return
	}
	for _, entry := range entries {
		if entry.IsDir() {
			continue
		}
		name := entry.Name()
		if strings.EqualFold(name, "TtT_ClearSheet.xlsx") {
			setPath(f.excel, filepath.Join(f.dir, name))
		}
		if f.csv.Text == "" && strings.EqualFold(filepath.Ext(name), ".csv") {
			setPath(f.csv, filepath.Join(f.dir, name))
		}
	}
}

func (f *form) picker(entry *widget.Entry, ext string) fyne.CanvasObject {
	browse := widget.NewButtonWithIcon("参照", theme.FolderIcon(), func() {
		d := dialog.NewFileOpen(func(file fyne.URIReadCloser, err error) {
			if err != nil {
				dialog.ShowError(err, f.window)
				return
			}
			if file != nil {
				defer file.Close()
				setPath(entry, filepath.FromSlash(file.URI().Path()))
			}
		}, f.window)
		d.SetTitleText(ext + " ファイルを選択")
		d.SetConfirmText("開く")
		d.SetDismissText("キャンセル")
		d.SetFilter(storage.NewExtensionFileFilter([]string{ext}))
		if entry.Text != "" {
			if location, err := storage.ListerForURI(storage.NewFileURI(filepath.Dir(entry.Text))); err == nil {
				d.SetLocation(location)
			}
		}
		d.Resize(f.window.Canvas().Size().Subtract(fyne.NewSize(24, 24)))
		d.Show()
	})
	return container.NewBorder(nil, nil, nil, browse, entry)
}

func (f *form) run() {
	if f.busy {
		return
	}
	f.busy = true
	excel, csv := f.excel.Text, f.csv.Text
	f.start.Disable()
	f.status.SetText("処理中…")
	progress := dialog.NewCustomWithoutButtons("スコアを取り込んでいます", widget.NewProgressBarInfinite(), f.window)
	progress.Show()
	f.window.SetCloseIntercept(func() {})
	go func() {
		result, err := score.Update(excel, csv)
		fyne.Do(func() {
			progress.Hide()
			f.window.SetCloseIntercept(nil)
			f.busy = false
			f.start.Enable()
			if err != nil {
				f.status.SetText("保存できませんでした")
				f.report("エラー", err.Error())
				return
			}
			summary := fmt.Sprintf("%d 譜面を更新しました", result.Updated)
			if result.Updated == 0 {
				summary = "更新対象はありませんでした"
			}
			f.status.SetText(summary)
			details := summary + "\n" + excel
			if result.Skipped > 0 {
				details += fmt.Sprintf("\n\n対象外の難易度を %d 行スキップしました。", result.Skipped)
			}
			if len(result.Missing) > 0 {
				details += fmt.Sprintf("\n\nExcel に見つからなかった楽曲（%d 曲）\n%s", len(result.Missing), strings.Join(result.Missing, "\n"))
			}
			f.report("取り込み結果", details)
		})
	}()
}

func (f *form) report(title, message string) {
	label := widget.NewLabel(message)
	label.Wrapping = fyne.TextWrapBreak
	label.Selectable = true
	scroll := container.NewVScroll(label)
	scroll.SetMinSize(fyne.NewSize(480, 135))
	dialog.NewCustom(title, "閉じる", scroll, f.window).Show()
}
