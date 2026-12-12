package score

import (
	"bytes"
	"fmt"
	"os"
	"path/filepath"
	"slices"
	"strings"
	"testing"

	"github.com/xuri/excelize/v2"
)

const english = "title,difficulty,highScore,FCCount,APCount\n"
const japanese = "\ufeff\"楽曲名\",\"難易度\",\"プレイモード\",\"ハイスコア\",\"フルコンボ回数\",\"パーフェクト回数\"\r\n"

func check(t *testing.T, err error) {
	t.Helper()
	if err != nil {
		t.Fatal(err)
	}
}

func read(t *testing.T, path string) []byte {
	t.Helper()
	data, err := os.ReadFile(path)
	check(t, err)
	return data
}

func fixture(t *testing.T, contents string, extra map[string]string) (string, string) {
	t.Helper()
	dir := t.TempDir()
	xlsx, csv := filepath.Join(dir, "テスト 表.xlsx"), filepath.Join(dir, "記録.CSV")
	book := excelize.NewFile()
	defer book.Close()
	check(t, book.SetSheetName("Sheet1", "ClearSheet"))
	for ref, v := range map[string]string{"B2": "Title", "I2": "S", "J2": "E", "K2": "U", "L2": "M", "M2": "C", "B3": "曲　", "B4": "曲", "B6": "曲,2"} {
		check(t, book.SetCellStr("ClearSheet", ref, v))
	}
	for ref, v := range extra {
		check(t, book.SetCellStr("ClearSheet", ref, v))
	}
	idx, err := book.NewSheet("CountSheet")
	check(t, err)
	book.SetActiveSheet(idx)
	check(t, book.SetCellFormula("CountSheet", "I3", "COUNTA(ClearSheet!I3:M3)"))
	check(t, book.SetCellFormula("ClearSheet", "M6", "1+1"))
	check(t, book.SaveAs(xlsx))
	check(t, os.WriteFile(csv, []byte(contents), 0600))
	return xlsx, csv
}

func TestBorders(t *testing.T) {
	for i, limit := range []int{500000, 600000, 700000, 800000, 700000} {
		d := difficulties[i]
		for _, n := range []int{limit - 1, limit} {
			t.Run(fmt.Sprintf("%s_%d", d.name, n), func(t *testing.T) {
				csv := fmt.Sprintf("%s曲,%s,%d,0,0\n", english, strings.ToLower(d.name), n)
				scores, _, err := readCSV(strings.NewReader(csv))
				check(t, err)
				want := "FL"
				if n == limit {
					want = "CL"
				}
				if got := statuses[scores[chart{"曲", d}]]; got != want {
					t.Fatalf("got %q, want %q", got, want)
				}
			})
		}
	}
}

func TestBestPlaysAndRepeat(t *testing.T) {
	x, c := fixture(t, english+"曲 ,Standard,0,1,0\n曲,STANDARD,0,0,0\n曲,expert,0,0,0\n曲,MANIAC,1,1,1\n\"曲,2\",Ultimate,700000,0,0\n不明,Standard,0,0,0\n不明,Expert,0,0,0\n曲,other,0,0,0\n", map[string]string{"I3": "FL", "J3": "AP"})
	r, err := Update(x, c)
	check(t, err)
	if r.Updated != 3 || r.Skipped != 1 || !slices.Equal(r.Missing, []string{"不明"}) {
		t.Fatal(r)
	}
	check(t, verify(x, "ClearSheet", map[string]string{"I3": "FC", "I4": "", "J3": "AP", "K6": "CL", "L3": "AP"}))
	b, err := excelize.OpenFile(x)
	check(t, err)
	formula, err := b.GetCellFormula("CountSheet", "I3")
	check(t, err)
	if formula != "COUNTA(ClearSheet!I3:M3)" || b.GetActiveSheetIndex() != 1 {
		t.Fatal(formula)
	}
	check(t, b.Close())
	before := read(t, x)
	r, err = Update(x, c)
	check(t, err)
	if r.Updated != 0 || !bytes.Equal(before, read(t, x)) {
		t.Fatal("repeat rewrote workbook")
	}
}

func TestJapaneseBOMAndCRLF(t *testing.T) {
	x, c := fixture(t, japanese+"\"曲\",\"CONNECT\",\"シングルプレイ\",900000,1,0\r\n曲,CONNECT,協力,1000000,1,1\r\n", nil)
	r, err := Update(x, c)
	check(t, err)
	if r.Updated != 1 {
		t.Fatal(r)
	}
	check(t, verify(x, "ClearSheet", map[string]string{"M3": "AP"}))
}

func TestRejectWithoutWriting(t *testing.T) {
	good := english + "曲,standard,0,1,0\n"
	for _, tc := range []struct {
		name, csv string
		extra     map[string]string
	}{
		{"bad number", good + "曲,expert,x,0,1\n", nil},
		{"row width", good + "曲,expert\n", nil},
		{"bad encoding", good + "\xff,expert,1,0,0\n", nil},
		{"missing header", "title\n曲\n", nil},
		{"header only", english, nil},
		{"no title", good, map[string]string{"B2": "wrong"}},
		{"wrong order", good, map[string]string{"J2": "C"}},
		{"custom value", good, map[string]string{"I3": "メモ"}},
		{"formula", english + "\"曲,2\",connect,1000000,1,1\n", nil},
		{"corrupt book", good, nil},
		{"read only", good, nil},
	} {
		t.Run(tc.name, func(t *testing.T) {
			x, c := fixture(t, tc.csv, tc.extra)
			if tc.name == "corrupt book" {
				check(t, os.WriteFile(x, []byte("bad"), 0600))
			}
			if tc.name == "read only" {
				check(t, os.Chmod(x, 0444))
				defer os.Chmod(x, 0600)
			}
			before := read(t, x)
			if _, err := Update(x, c); err == nil {
				t.Fatal("expected error")
			}
			if !bytes.Equal(before, read(t, x)) {
				t.Fatal("overwritten")
			}
			entries, err := os.ReadDir(filepath.Dir(x))
			check(t, err)
			if len(entries) != 2 {
				t.Fatal(entries)
			}
		})
	}
}

// Run against a copy of the upstream release without redistributing its workbook.
func TestUpstream(t *testing.T) {
	src := os.Getenv("TTT_CLEARSHEET")
	if src == "" {
		t.Skip("set TTT_CLEARSHEET to the v1.2.17 workbook")
	}
	x, c := fixture(t, english+"キミとのテトテコネクト,STANDARD,500000,0,0\n", nil)
	check(t, os.WriteFile(x, read(t, src), 0600))
	r, err := Update(x, c)
	check(t, err)
	if r.Updated != 1 {
		t.Fatal(r)
	}
	check(t, verify(x, "ClearSheet", map[string]string{"I3": "CL", "B4": "knock knock"}))
	b, err := excelize.OpenFile(x)
	check(t, err)
	defer b.Close()
	formula, err := b.GetCellFormula("CountSheet", "B4")
	check(t, err)
	cached, err := b.GetCellValue("CountSheet", "B4")
	check(t, err)
	style, err := b.GetCellStyle("ClearSheet", "I3")
	check(t, err)
	rules, err := b.GetConditionalFormats("ClearSheet")
	check(t, err)
	tables, err := b.GetTables("ClearSheet")
	check(t, err)
	if formula != `COUNTIFS(ClearSheet!I:I,"CL")+B9` || cached != "" || style != 9 || len(rules["I1:M1048576"]) != 4 || len(tables) != 1 {
		t.Fatalf("formula=%s cache=%q style=%d rules=%v tables=%d", formula, cached, style, rules, len(tables))
	}
}
