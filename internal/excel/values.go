package excel

import (
	"math"
	"strconv"
	"strings"
	"time"
)

// Excel stores dates as a serial day count. The 1900 system's epoch is
// 1899-12-30 rather than 1900-01-01 because Excel deliberately reproduces
// Lotus 1-2-3's bug of treating 1900 as a leap year; offsetting the epoch by
// two days makes every serial from 1900-03-01 onwards land on the right date.
var (
	epoch1900 = time.Date(1899, time.December, 30, 0, 0, 0, 0, time.UTC)
	epoch1904 = time.Date(1904, time.January, 1, 0, 0, 0, 0, time.UTC)
)

// SerialToTime converts an Excel date serial to a time.
func SerialToTime(serial float64, date1904 bool) time.Time {
	epoch := epoch1900
	if date1904 {
		epoch = epoch1904
	}
	// Whole days and the time-of-day fraction are handled separately so that
	// rounding error in the fraction cannot move the date.
	days, frac := math.Modf(serial)
	d := epoch.AddDate(0, 0, int(days))
	return d.Add(time.Duration(math.Round(frac * float64(24*time.Hour))))
}

// FormatSerialISO renders a date serial as ISO-8601: a bare date when there
// is no time of day, otherwise a full timestamp. Neither the raw serial
// (unreadable) nor a locale format such as "04-30-26" (ambiguous) is used.
func FormatSerialISO(serial float64, date1904 bool) string {
	t := SerialToTime(serial, date1904)
	if _, frac := math.Modf(serial); frac == 0 {
		return t.Format("2006-01-02")
	}
	return t.Format("2006-01-02T15:04:05")
}

// FormatNumber renders a stored number as the shortest decimal that
// round-trips to the same float64, so no precision is lost and every backend
// emits identical text for the same value. Excel writes doubles at full
// precision with an exponent ("2.1974490000000003E-2"); that is never shown.
func FormatNumber(f float64) string {
	if math.IsNaN(f) || math.IsInf(f, 0) {
		return strconv.FormatFloat(f, 'g', -1, 64)
	}
	if f == math.Trunc(f) && math.Abs(f) < 1e15 {
		return strconv.FormatInt(int64(f), 10)
	}
	if abs := math.Abs(f); abs != 0 && (abs < 1e-9 || abs >= 1e15) {
		return strconv.FormatFloat(f, 'G', -1, 64)
	}
	return strconv.FormatFloat(f, 'f', -1, 64)
}

// ErrorValues are Excel's error literals.
var ErrorValues = [...]string{"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA", "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!"}

// IsErrorValue reports whether s is an Excel error literal.
func IsErrorValue(s string) bool {
	if len(s) < 4 || s[0] != '#' {
		return false
	}
	for _, e := range ErrorValues {
		if strings.EqualFold(s, e) {
			return true
		}
	}
	return false
}

// NumberFormatIsDate reports whether a number-format code renders a date or a
// time. Quoted literals and bracketed sections ([Red], [$-409], [h]) are
// removed first so that, say, 0.00"m" is not mistaken for a month token.
func NumberFormatIsDate(code string) bool {
	var sb strings.Builder
	inQuote, inBracket := false, false
	for i := 0; i < len(code); i++ {
		c := code[i]
		switch {
		case c == '"':
			inQuote = !inQuote
		case c == '[' && !inQuote:
			inBracket = true
		case c == ']' && !inQuote:
			inBracket = false
		case inQuote || inBracket:
		case c == '\\' && i+1 < len(code):
			i++
		default:
			sb.WriteByte(c)
		}
	}
	return strings.ContainsAny(strings.ToLower(sb.String()), "ymdhs")
}

// BuiltInFormatIsDate reports whether an OOXML built-in number format ID is a
// date or time format (ECMA-376 §18.8.30).
func BuiltInFormatIsDate(id int) bool {
	return (id >= 14 && id <= 22) || (id >= 45 && id <= 47)
}
