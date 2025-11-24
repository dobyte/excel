package excel

import (
	"math"
	"strconv"
	"strings"
)

// 转换为列
func convToCol(cols int) string {
	var conv = func(x, b int) []int {
		var n = 1
		for x > int(math.Pow(float64(b), float64(n))) {
			n++
		}

		s := make([]int, n, n)
		for x%b != 0 {
			n--
			s[n] = x % b
			x = x / b
		}
		return s
	}

	s := conv(cols, 26)

	chars := make([]string, 0, len(s))
	for _, i := range s {
		chars = append(chars, string('A'+rune(i)))
	}

	return strings.Join(chars, "")
}

// 转换为轴标识
func convToAxis(rows int, cols int) string {
	return convToCol(cols) + strconv.Itoa(rows)
}
