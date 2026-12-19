package openpyxl

import (
	"fmt"
	"math"
	"regexp"
	"strings"
	"time"
)

// Excel stores local wall-clock values with no zone offset.
// Excel 保存本地钟表时间，不记录时区偏移量。
func wallTime(t time.Time) time.Time {
	return time.Date(t.Year(), t.Month(), t.Day(), t.Hour(), t.Minute(), t.Second(), t.Nanosecond(), time.UTC).Truncate(time.Millisecond)
}

const dayMillis = 86400000
const (
	calendar = 1
	elapsed  = 2
)

var literals = regexp.MustCompile(`"[^"]*"|[\\_].|\[[^\]]*\]`)

func dateKind(format string) int {
	if format == "General" || format == "" {
		return 0
	}
	section, _, _ := strings.Cut(strings.ToLower(format), ";")
	duration := false
	section = literals.ReplaceAllStringFunc(section, func(part string) string {
		switch part {
		case "[h]", "[hh]", "[m]", "[mm]", "[s]", "[ss]":
			duration = true
		}
		return ""
	})
	if duration {
		return elapsed
	}
	if strings.ContainsAny(section, "dymhs") {
		return calendar
	}
	return 0
}

func epoch(mac bool) time.Time {
	if mac {
		return time.Date(1904, 1, 1, 0, 0, 0, 0, time.UTC)
	}
	return time.Date(1899, 12, 30, 0, 0, 0, 0, time.UTC)
}

func serialDate(n float64, mac bool, kind int) (any, error) {
	if kind == elapsed {
		ms := math.RoundToEven(n * dayMillis)
		if math.Abs(ms) > float64(math.MaxInt64/int64(time.Millisecond)) {
			return nil, fmt.Errorf("duration out of range")
		}
		return time.Duration(ms) * time.Millisecond, nil
	}
	if n < -700000 || n > 3000000 {
		return nil, fmt.Errorf("date out of range")
	}
	day := math.Floor(n)
	ms := int64(math.RoundToEven((n - day) * dayMillis))
	if n >= 0 && n < 1 && ms < dayMillis {
		return time.Date(0, 1, 1, 0, 0, 0, 0, time.UTC).Add(time.Duration(ms) * time.Millisecond), nil
	}
	// 1900 日期系统保留了虚构的 2 月 29 日。序号 59 和 60 都映射到 2 月 28 日，
	// 写回时只能得到 59。1904 日期系统无需此修正。
	// Excel includes a fictitious leap day in 1900. Both 59 and 60 map to Feb 28.
	// Serial 60 therefore round-trips as 59. The 1904 system needs no adjustment.
	if !mac && n > 0 && n < 60 {
		day++
	}
	t := epoch(mac).AddDate(0, 0, int(day)).Add(time.Duration(ms) * time.Millisecond)
	if t.Year() < 1 || t.Year() > 9999 {
		return nil, fmt.Errorf("date out of range")
	}
	return t, nil
}

func excelNumber(value any, mac bool) float64 {
	if d, ok := value.(time.Duration); ok {
		return float64(d.Milliseconds()) / dayMillis
	}
	t := value.(time.Time)
	ms := t.Sub(t.Truncate(24 * time.Hour)).Milliseconds()
	if t.Year() == 0 {
		return float64(ms) / dayMillis
	}
	delta := t.UnixMilli() - epoch(mac).UnixMilli()
	if !mac && delta >= dayMillis && delta < 61*dayMillis {
		delta -= dayMillis
	}
	return float64(delta) / dayMillis
}

func parseISO(v string) (time.Time, error) {
	for _, layout := range []string{time.RFC3339, "2006-01-02T15:04:05", "2006-01-02T15:04", "2006-01-02", "15:04:05", "15:04"} {
		if t, err := time.Parse(layout, v); err == nil {
			return wallTime(t), nil
		}
	}
	return time.Time{}, fmt.Errorf("invalid ISO date %q", v)
}

// Date1904 reports which date system is used for numeric dates.
// Date1904 返回数值日期是否采用 1904 日期系统。
func (b *Workbook) Date1904() bool { return b.date1904 }

// SetDate1904 switches the epoch while retaining decoded dates and times.
// SetDate1904 切换日期基准，保留已解码的日期和时间。
func (b *Workbook) SetDate1904(mac bool) {
	if b.date1904 == mac {
		return
	}
	b.date1904 = mac
	b.settings.epochChanged = true
	for _, s := range b.sheets {
		for p, c := range s.cells {
			if c.DataType == "d" {
				s.touch(p)
			}
		}
	}
}
