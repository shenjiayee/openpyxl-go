package openpyxl

import (
	"errors"
	"os"
	"os/exec"
	"path/filepath"
	"reflect"
	"testing"
	"time"
)

func must(t *testing.T, err error) {
	t.Helper()
	if err != nil {
		t.Fatal(err)
	}
}

func TestMerge(t *testing.T) {
	b := NewWorkbook()
	s, err := b.AddSheet("Sheet")
	must(t, err)
	must(t, s.SetCell("A1", 1))
	must(t, s.SetCell("B1", 2))
	must(t, s.MergeCells("a1:c3"))
	must(t, s.MergeCells("A1:C3"))
	for _, ref := range []string{"B2:D4", "D4:A1", "A1", "A1:A1", "A1:XFE1"} {
		if s.MergeCells(ref) == nil {
			t.Fatal(ref)
		}
	}
	if s.SetCell("B1", 1) == nil || s.SetStyle("C3", Style{}) == nil {
		t.Fatal("covered cell writable")
	}
	c, err := s.Cell("B1")
	must(t, err)
	if c.Value != nil {
		t.Fatal(c)
	}
	if r, c := s.Size(); r != 3 || c != 3 {
		t.Fatal(r, c)
	}
	file := filepath.Join(t.TempDir(), "merge.xlsx")
	must(t, b.Save(file))
	b, err = LoadWorkbook(file)
	must(t, err)
	s = b.Sheets()[0]
	if !reflect.DeepEqual(s.MergedRanges(), []string{"A1:C3"}) {
		t.Fatal(s.MergedRanges())
	}
	must(t, s.UnmergeCells("A1:C3"))
	if r, c := s.Size(); r != 1 || c != 1 {
		t.Fatal(r, c)
	}
	must(t, s.SetCell("C3", false))
}

func TestDatesAndStyles(t *testing.T) {
	for n, date := range map[float64]string{1: "1900-01-01", 59: "1900-02-28", 60: "1900-02-28", 61: "1900-03-01", 2958465: "9999-12-31"} {
		v, err := serialDate(n, false, calendar)
		must(t, err)
		if v.(time.Time).Format(time.DateOnly) != date {
			t.Fatal(v)
		}
		if n != 60 && excelNumber(v, false) != n {
			t.Fatal(n)
		}
	}
	b := NewWorkbook()
	s, err := b.AddSheet("日期")
	must(t, err)
	stamp := time.Date(2026, 12, 18, 10, 0, 0, 0, time.FixedZone("UTC+8", 28800))
	must(t, s.SetCell("A1", stamp))
	must(t, s.SetCell("B1", 26*time.Hour))
	must(t, s.SetStyle("A1", Style{Bold: true, FontColor: "112233", Horizontal: "center", Bottom: Border{"thin", "ABCDEF"}}))
	must(t, s.SetStyle("C2", Style{FillColor: "FF0000"}))
	if s.SetStyle("A1", Style{NumberFormat: "0.0"}) == nil {
		t.Fatal("incompatible date format")
	}
	if s.SetStyle("A2", Style{FontColor: "no"}) == nil {
		t.Fatal("invalid color")
	}
	file := filepath.Join(t.TempDir(), "dates.xlsx")
	must(t, b.Save(file))
	out, err := LoadWorkbook(file)
	must(t, err)
	sh := out.Sheets()[0]
	for ref, want := range map[string]any{"A1": wallTime(stamp), "B1": 26 * time.Hour} {
		c, err := sh.Cell(ref)
		must(t, err)
		if c.Value != want {
			t.Fatalf("%s: %v", ref, c)
		}
	}
	style, err := sh.Style("A1")
	must(t, err)
	if !style.Bold || style.FontColor != "FF112233" || style.Bottom.Style != "thin" {
		t.Fatal(style)
	}
}

func TestStream(t *testing.T) {
	r, err := OpenReadOnly("testdata/basic.xlsx", ReadOptions{DataOnly: true})
	must(t, err)
	defer r.Close()
	if !reflect.DeepEqual(r.SheetNames(), []string{"数据", "Empty"}) {
		t.Fatal(r.SheetNames())
	}
	stop := errors.New("stop")
	if err := r.Rows("数据", func(int, []RowCell) error { return stop }); err != stop {
		t.Fatal(err)
	}
	count := 0
	must(t, r.Rows("数据", func(row int, c []RowCell) error {
		count++
		if row == 1 && (len(c) != 4 || c[3].Value != nil) {
			t.Fatal(c)
		}
		if row == 3 && (len(c) != 1 || c[0].Column != 2 || c[0].Value != "尾行") {
			t.Fatal(c)
		}
		return nil
	}))
	if count != 2 {
		t.Fatal(count)
	}
	must(t, r.Rows("Empty", func(int, []RowCell) error { return stop }))
	must(t, r.Close())
	if err := r.Rows("数据", func(int, []RowCell) error { return nil }); !errors.Is(err, os.ErrClosed) {
		t.Fatal(err)
	}
}

func TestPythonInterop(t *testing.T) {
	python := os.Getenv("OPENPYXL_PYTHON")
	if python == "" {
		python = filepath.Join(".venv", "Scripts", "python.exe")
		if _, err := os.Stat(python); os.IsNotExist(err) {
			t.Skip("set OPENPYXL_PYTHON to run interoperability tests")
		}
	}
	for _, mode := range []string{"windows", "mac", "iso"} {
		t.Run(mode, func(t *testing.T) {
			run := func(action, path string) {
				t.Helper()
				if data, err := exec.Command(python, "-B", "scripts/interop.py", action, path, mode).CombinedOutput(); err != nil {
					t.Fatalf("%v: %s", err, data)
				}
			}
			dir := t.TempDir()
			src, dst := filepath.Join(dir, "source.xlsx"), filepath.Join(dir, "result.xlsx")
			run("create", src)
			stamp := time.Date(2024, 2, 29, 13, 14, 15, 123000000, time.UTC)
			clock := time.Date(0, 1, 1, 9, 15, 42, 0, time.UTC)
			want := []any{stamp, clock, 49*time.Hour + 10*time.Minute, 0.125, "=D5*2"}
			r, err := OpenReadOnly(src, ReadOptions{})
			must(t, err)
			defer r.Close()
			seen := false
			must(t, r.Rows("数据", func(index int, cells []RowCell) error {
				if index == 5 {
					seen = true
					if len(cells) != len(want) {
						t.Fatal(cells)
					}
					for i, v := range cells {
						if v.Value != want[i] {
							t.Fatalf("column %d: %v want %v", v.Column, v.Value, want[i])
						}
					}
				}
				return nil
			}))
			if !seen {
				t.Fatal("missing row")
			}
			b, err := LoadWorkbook(src)
			must(t, err)
			s := b.Sheets()[0]
			must(t, s.SetCell("A7", stamp))
			must(t, s.SetStyle("A7", Style{Strike: true, FillColor: "00FF00"}))
			must(t, s.MergeCells("A7:B7"))
			must(t, b.Save(dst))
			run("check", dst)
		})
	}
}

func TestFormulaCache(t *testing.T) {
	file := testSheet(t, `<worksheet><sheetData><row r="1">
 <c r="A1"><f>6*7</f><v>42</v></c>
 <c t="str"><f>"hello"</f><v>hello</v></c>
 <c t="b"><f>TRUE()</f><v>1</v></c>
 <c t="e"><f>1/0</f><v>#DIV/0!</v></c>
 <c><f>NOW()</f></c>
 </row></sheetData></worksheet>`)
	b, err := LoadWithOptions(file, ReadOptions{DataOnly: true})
	must(t, err)
	for ref, want := range map[string]Cell{"A1": {"n", 42.0}, "B1": {"s", "hello"}, "C1": {"b", true}, "D1": {"e", "#DIV/0!"}, "E1": {"n", nil}} {
		c, err := b.Sheets()[0].Cell(ref)
		must(t, err)
		if c != want {
			t.Fatalf("%s: got %v, want %v", ref, c, want)
		}
	}
	b, err = LoadWorkbook(file)
	must(t, err)
	c, err := b.Sheets()[0].Cell("A1")
	must(t, err)
	if c.Value != "=6*7" {
		t.Fatal(c)
	}
}

func TestInvalidSheet(t *testing.T) {
	for _, line := range []string{
		`<c r="A2"/>`, `<c s="1"/>`, `<c t="b"><v>2</v></c>`, `<c t="s"><v>-1</v></c>`,
		`<c t="d"><v>invalid</v></c>`, `<c><v>NaN</v></c>`, `<c><f t="shared"/></c>`, `<c>`,
	} {
		file := testSheet(t, "<worksheet><sheetData><row>"+line+"</row></sheetData></worksheet>")
		if _, err := LoadWorkbook(file); err == nil {
			t.Errorf("accepted %s", line)
		}
	}
}

func TestEpochDay(t *testing.T) {
	for _, mac := range []bool{false, true} {
		b := NewWorkbook()
		b.date1904 = mac
		s, err := b.AddSheet("dates")
		must(t, err)
		original := epoch(mac).Add(12 * time.Hour)
		must(t, s.SetCell("A1", original))
		must(t, s.SetCell("A2", time.Date(0, 1, 1, 12, 0, 0, 0, time.UTC)))
		file := filepath.Join(t.TempDir(), "epoch.xlsx")
		must(t, b.Save(file))
		out, err := LoadWorkbook(file)
		must(t, err)
		c, err := out.Sheets()[0].Cell("A1")
		must(t, err)
		if c.Value != original {
			t.Fatal(c)
		}
		c, err = out.Sheets()[0].Cell("A2")
		must(t, err)
		if c.Value.(time.Time).Year() != 0 {
			t.Fatal(c)
		}
	}
}

func TestStreamingStopsBeforeMalformedTail(t *testing.T) {
	file := testSheet(t, `<worksheet><sheetData><row><c><v>1</v></c></row><row r="1048576"><c r="XFD1048576"><v>2</v></c></row><row>`)
	r, err := OpenReadOnly(file, ReadOptions{})
	must(t, err)
	defer r.Close()
	stop := errors.New("done")
	err = r.Rows("Test", func(row int, c []RowCell) error {
		if row == maxRow {
			if len(c) != 1 || c[0].Column != maxCol {
				t.Fatal(c)
			}
			return stop
		}
		return nil
	})
	if err != stop {
		t.Fatal(err)
	}
	if err := r.Rows("Test", func(int, []RowCell) error { return nil }); err == nil {
		t.Fatal("missing XML error")
	}
}

type failingWriter struct{ err error }

func (w failingWriter) Write([]byte) (int, error) { return 0, w.err }

func TestWriteFailure(t *testing.T) {
	b := NewWorkbook()
	file := filepath.Join(t.TempDir(), "empty.xlsx")
	if b.Save(file) == nil {
		t.Fatal("empty workbook accepted")
	}
	if _, err := os.Stat(file); !os.IsNotExist(err) {
		t.Fatal("partial output left behind")
	}
	s, err := b.AddSheet("Sheet")
	must(t, err)
	must(t, s.SetCell("A1", "text"))
	failed := errors.New("write failed")
	if err := b.Write(failingWriter{failed}); !errors.Is(err, failed) {
		t.Fatal(err)
	}
	if err := s.writeSheet(failingWriter{failed}); !errors.Is(err, failed) {
		t.Fatal(err)
	}
}
