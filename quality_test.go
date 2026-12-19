package openpyxl

import (
	"bytes"
	"fmt"
	"io"
	"strconv"
	"strings"
	"sync"
	"testing"
)

func FuzzReference(f *testing.F) {
	for _, v := range []string{"A1", "xfd1048576", "Z0", "AA2", "004", "A1:XFD1048576", "数据", "$A$1", "A\x00"} {
		f.Add(v)
	}
	f.Fuzz(func(t *testing.T, ref string) {
		if p, err := parseRef(ref); err == nil {
			if !validPos(p) {
				t.Fatalf("invalid position %+v", p)
			}
			back, err := parseRef(p.String())
			if err != nil || back != p {
				t.Fatal(p, back, err)
			}
		}
		if area, err := cellRegion(ref); err == nil {
			if !validPos(area.first) || !validPos(area.last) || !area.contains(area.first) || !area.contains(area.last) {
				t.Fatal(area)
			}
		}
	})
}

func FuzzFormula(f *testing.F) {
	for _, v := range []string{"=SUM(A1:B2)", "=LOG10($A1)+B$2", "='销售'!C1", `=IF(A1,"A1","")`, "=Table1[[#Headers],[Foo]]", "=1E-3/2", "=A:A+1:2"} {
		f.Add(v)
	}
	f.Fuzz(func(t *testing.T, v string) {
		if len(v) > 4096 {
			return
		}
		tokens, err := TokenizeFormula(v)
		if err == nil {
			var out strings.Builder
			for _, tok := range tokens {
				out.WriteString(tok.Text)
			}
			if out.String() != v {
				t.Fatal("tokenizer lost content")
			}
		}
		_, _ = TranslateFormula(v, "A1", "C3")
	})
}

func TestConcurrentSnapshots(t *testing.T) {
	b, err := LoadWorkbook("testdata/basic.xlsx")
	must(t, err)
	s := b.Sheets()[0]
	must(t, s.SetCell("D2", Formula("=B1+1")))
	must(t, s.SetStyle("A1", Style{Bold: true}))
	var ref bytes.Buffer
	must(t, b.Write(&ref))
	const workers = 8
	var wg sync.WaitGroup
	for i := 0; i < workers; i++ {
		wg.Add(1)
		go func() {
			defer wg.Done()
			var data bytes.Buffer
			if err := b.Write(&data); err != nil {
				t.Error(err)
				return
			}
			if !bytes.Equal(ref.Bytes(), data.Bytes()) {
				t.Error("non-deterministic output")
			}
		}()
	}
	wg.Wait()
}

func BenchmarkWriteOnly(b *testing.B) {
	b.ReportAllocs()
	for b.Loop() {
		w := NewWriteOnly(io.Discard)
		if err := w.StartSheet("Sales"); err != nil {
			b.Fatal(err)
		}
		for i := 0; i < 10000; i++ {
			if err := w.Append(i, "region", float64(i)*1.25, i%2 == 0); err != nil {
				b.Fatal(err)
			}
		}
		if err := w.Close(); err != nil {
			b.Fatal(err)
		}
	}
}
func BenchmarkReadOnly(b *testing.B) {
	file := b.TempDir() + "/data.xlsx"
	wb := NewWorkbook()
	sheet, _ := wb.AddSheet("Data")
	for i := 0; i < 10000; i++ {
		if err := sheet.Append(i, "group"+strconv.Itoa(i%3), 42.5, true); err != nil {
			b.Fatal(err)
		}
	}
	if err := wb.Save(file); err != nil {
		b.Fatal(err)
	}
	b.ReportAllocs()
	for b.Loop() {
		r, err := OpenReadOnly(file, ReadOptions{})
		if err != nil {
			b.Fatal(err)
		}
		err = r.Rows("Data", func(i int, row []RowCell) error {
			if len(row) != 4 {
				return fmt.Errorf("row %d", i)
			}
			return nil
		})
		if err != nil {
			b.Fatal(err)
		}
		if err := r.Close(); err != nil {
			b.Fatal(err)
		}
	}
}
