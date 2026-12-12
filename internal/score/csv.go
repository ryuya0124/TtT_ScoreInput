package score

import (
	"bufio"
	"encoding/csv"
	"errors"
	"fmt"
	"io"
	"slices"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"
)

type difficulty struct {
	name, column string
	border       int
}

// Keep the order of the result columns in ClearSheet.
var difficulties = []difficulty{
	{"STANDARD", "I", 500000},
	{"EXPERT", "J", 600000},
	{"ULTIMATE", "K", 700000},
	{"MANIAC", "L", 800000},
	{"CONNECT", "M", 700000},
}

var statuses = []string{"", "FL", "CL", "FC", "AP"}

func (d difficulty) rank(score, fc, ap int) int {
	switch {
	case ap > 0:
		return 4
	case fc > 0:
		return 3
	case score >= d.border:
		return 2
	default:
		return 1
	}
}

var formats = [][5]string{
	{"title", "difficulty", "highScore", "FCCount", "APCount"},
	{"楽曲名", "難易度", "ハイスコア", "フルコンボ回数", "パーフェクト回数"},
}

func columns(header []string) ([5]int, error) {
	var indices [5]int
	for _, format := range formats {
		for i, name := range format {
			indices[i] = slices.Index(header, name)
			if indices[i] < 0 {
				break
			}
			if slices.Contains(header[indices[i]+1:], name) {
				return indices, fmt.Errorf("CSVの列「%s」が重複しています", name)
			}
			if i == len(format)-1 {
				return indices, nil
			}
		}
	}
	return indices, errors.New("CSVに楽曲名・難易度・ハイスコア・フルコンボ回数・パーフェクト回数の列が必要です（日本語または英語形式）")
}

func titleKey(s string) string { return strings.TrimRightFunc(s, unicode.IsSpace) }

type chart struct {
	title string
	difficulty
}

// Consolidate duplicate plays (including different play modes) before editing.
func readCSV(src io.Reader) (map[chart]int, int, error) {
	input := bufio.NewReader(src)
	if bom, _ := input.Peek(3); string(bom) == "\xef\xbb\xbf" {
		input.Discard(3)
	}
	r := csv.NewReader(input)
	header, err := r.Read()
	if err != nil {
		return nil, 0, fmt.Errorf("CSVの見出しを読み込めません: %w", err)
	}
	idx, err := columns(header)
	if err != nil {
		return nil, 0, err
	}
	best := make(map[chart]int)
	skipped := 0
	for {
		row, err := r.Read()
		if err == io.EOF {
			break
		}
		if err != nil {
			return nil, 0, fmt.Errorf("CSVの形式を確認してください: %w", err)
		}
		line, _ := r.FieldPos(0)
		title := titleKey(row[idx[0]])
		if strings.TrimSpace(title) == "" || !utf8.ValidString(title) {
			return nil, 0, fmt.Errorf("CSV %d行目の楽曲名を確認してください（UTF-8）", line)
		}
		name := strings.ToUpper(strings.TrimSpace(row[idx[1]]))
		i := slices.IndexFunc(difficulties, func(d difficulty) bool { return name == d.name })
		if i < 0 {
			skipped++
			continue
		}
		var values [3]int
		for j, col := range idx[2:] {
			n, err := strconv.Atoi(strings.TrimSpace(row[col]))
			if err != nil || n < 0 {
				return nil, 0, fmt.Errorf("CSV %d行目の「%s」は0以上の整数で指定してください", line, header[col])
			}
			values[j] = n
		}
		key := chart{title, difficulties[i]}
		best[key] = max(best[key], key.rank(values[0], values[1], values[2]))
	}
	if len(best) == 0 {
		return nil, 0, errors.New("CSVに取り込める難易度のデータがありません")
	}
	return best, skipped, nil
}
