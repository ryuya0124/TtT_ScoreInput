package score

import (
	"bytes"
	"errors"
	"fmt"
	"maps"
	"os"
	"path/filepath"
	"slices"
	"strconv"
	"strings"

	"github.com/xuri/excelize/v2"
)

type Result struct {
	Updated int
	Skipped int
	Missing []string
}

func Update(xlsx, csv string) (Result, error) {
	if !strings.EqualFold(filepath.Ext(xlsx), ".xlsx") || !strings.EqualFold(filepath.Ext(csv), ".csv") {
		return Result{}, errors.New("Excel（.xlsx）とスコア（.csv）を選択してください")
	}
	file, err := os.Open(csv)
	if err != nil {
		return Result{}, fmt.Errorf("CSVを開けません: %w", err)
	}
	defer file.Close()
	best, skipped, err := readCSV(file)
	if err != nil {
		return Result{}, err
	}

	path, err := filepath.EvalSymlinks(xlsx)
	if err != nil {
		return Result{}, fmt.Errorf("Excelファイルを確認してください: %w", err)
	}
	data, err := os.ReadFile(path)
	if err != nil {
		return Result{}, fmt.Errorf("Excelファイルを読み込めません: %w", err)
	}
	book, err := excelize.OpenReader(bytes.NewReader(data))
	if err != nil {
		return Result{}, fmt.Errorf("Excelファイルを開けません: %w", err)
	}
	defer book.Close()

	// Read titles and write statuses on the same sheet, even if CountSheet is active.
	sheet := "ClearSheet"
	if names := book.GetSheetList(); len(names) == 0 {
		return Result{}, errors.New("シートがありません")
	} else if !slices.Contains(names, sheet) {
		sheet = names[0]
	}
	titles, err := indexTitles(book, sheet)
	if err != nil {
		return Result{}, err
	}

	missing := make(map[string]bool)
	changes := make(map[string]string)
	for key, rank := range best {
		row, ok := titles[key.title]
		if !ok {
			missing[key.title] = true
			continue
		}
		cell := key.column + strconv.Itoa(row)
		old, err := book.GetCellValue(sheet, cell, excelize.Options{RawCellValue: true})
		if err != nil {
			return Result{}, err
		}
		formula, err := book.GetCellFormula(sheet, cell)
		if err != nil {
			return Result{}, err
		}
		current := slices.Index(statuses, strings.ToUpper(strings.TrimSpace(old)))
		if formula != "" || current < 0 {
			return Result{}, fmt.Errorf("%s の %s に数式または判定以外の値があります。保存を中止しました", sheet, cell)
		}
		if rank > current {
			changes[cell] = statuses[rank]
		}
	}

	result := Result{len(changes), skipped, slices.Sorted(maps.Keys(missing))}
	if len(changes) == 0 {
		return result, nil
	}
	for cell, value := range changes {
		if err := book.SetCellStr(sheet, cell, value); err != nil {
			return Result{}, err
		}
	}
	// CountSheet has cached COUNTIFS results. Ask Excel to refresh them on open.
	if err := book.UpdateLinkedValue(); err != nil {
		return Result{}, err
	}
	recalc := true
	if err := book.SetCalcProps(&excelize.CalcPropsOptions{FullCalcOnLoad: &recalc}); err != nil {
		return Result{}, err
	}
	if err := save(book, path, data, sheet, changes); err != nil {
		return Result{}, fmt.Errorf("Excelを保存できません。ファイルを閉じて確認してください: %w", err)
	}
	return result, nil
}

func indexTitles(book *excelize.File, sheet string) (map[string]int, error) {
	rows, err := book.GetRows(sheet, excelize.Options{RawCellValue: true})
	if err != nil {
		return nil, err
	}
	if len(rows) < 3 || len(rows[1]) < 13 {
		return nil, errors.New("クリアシートの2行目の見出しと楽曲一覧を確認してください")
	}
	col := slices.Index(rows[1], "Title")
	if col < 0 {
		return nil, errors.New("2行目に Title 列が見つかりません")
	}
	for i, d := range difficulties {
		heading := strings.ToUpper(strings.TrimSpace(rows[1][8+i]))
		if heading != d.name[:1] && heading != d.name {
			return nil, fmt.Errorf("%s2 が %s の判定列ではありません", d.column, d.name)
		}
	}
	titles := make(map[string]int)
	for i, row := range rows[2:] {
		if col >= len(row) {
			continue
		}
		if title := titleKey(row[col]); title != "" && titles[title] == 0 {
			titles[title] = i + 3
		}
	}
	return titles, nil
}

// Stage in the same directory. A failed write, validation or rename leaves the original intact.
func save(book *excelize.File, path string, original []byte, sheet string, changes map[string]string) error {
	tmp, err := os.CreateTemp(filepath.Dir(path), ".ttt-*.xlsx")
	if err != nil {
		return err
	}
	name := tmp.Name()
	defer os.Remove(name)
	if err := book.Write(tmp); err != nil {
		tmp.Close()
		return err
	}
	if err := tmp.Close(); err != nil {
		return err
	}
	if err := verify(name, sheet, changes); err != nil {
		return err
	}

	info, err := os.Stat(path)
	if err != nil {
		return err
	}
	if info.Mode().Perm()&0222 == 0 {
		return os.ErrPermission
	}
	if err := os.Chmod(name, info.Mode().Perm()); err != nil {
		return err
	}
	current, err := os.ReadFile(path)
	if err != nil {
		return err
	}
	if !bytes.Equal(current, original) {
		return errors.New("処理中に元のファイルが変更されました")
	}
	return os.Rename(name, path)
}

func verify(path, sheet string, changes map[string]string) error {
	check, err := excelize.OpenFile(path)
	if err != nil {
		return err
	}
	defer check.Close()
	for cell, want := range changes {
		got, err := check.GetCellValue(sheet, cell)
		if err != nil {
			return err
		}
		if got != want {
			return fmt.Errorf("%s の保存結果が一致しません", cell)
		}
	}
	return nil
}
