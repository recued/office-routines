package data

import (
	"fmt"
	"strconv"
	"strings"
)

// ScaledInteger parses an exact decimal at the requested scale.
func ScaledInteger(text string, scale int) (int64, error) {
	sign := ""
	if strings.HasPrefix(text, "-") || strings.HasPrefix(text, "+") {
		sign, text = text[:1], text[1:]
	}
	exponent := int64(0)
	if i := strings.IndexAny(text, "eE"); i >= 0 {
		var err error
		exponent, err = strconv.ParseInt(text[i+1:], 10, 32)
		if err != nil {
			return 0, fmt.Errorf("invalid decimal exponent")
		}
		text = text[:i]
	}
	whole, fractional, _ := strings.Cut(text, ".")
	if len(whole)+len(fractional) == 0 {
		return 0, fmt.Errorf("decimal needs digits")
	}
	for _, digits := range []string{whole, fractional} {
		for _, char := range digits {
			if char < '0' || char > '9' {
				return 0, fmt.Errorf("invalid decimal digit")
			}
		}
	}
	digits := strings.TrimLeft(whole+fractional, "0")
	if digits == "" {
		return 0, nil
	}
	shift := exponent + int64(scale) - int64(len(fractional))
	if shift < 0 {
		cut := int64(len(digits)) + shift
		if cut <= 0 || strings.Trim(digits[cut:], "0") != "" {
			return 0, fmt.Errorf("decimal has more than %d places", scale)
		}
		digits = digits[:cut]
	} else {
		if int64(len(digits))+shift > 19 {
			return 0, fmt.Errorf("decimal exceeds the exact 64-bit range")
		}
		digits += strings.Repeat("0", int(shift))
	}
	return strconv.ParseInt(sign+digits, 10, 64)
}

// DecimalText represents a scaled integer using that scale.
func DecimalText(number int64, scale int) string {
	result := strconv.FormatInt(number, 10)
	if scale == 0 {
		return result
	}
	digits, negative := strings.CutPrefix(result, "-")
	if len(digits) <= scale {
		digits = strings.Repeat("0", scale-len(digits)+1) + digits
	}
	point := len(digits) - scale
	result = digits[:point] + "." + digits[point:]
	if negative {
		result = "-" + result
	}
	return result
}
