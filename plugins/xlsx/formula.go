package xlsx

import (
	"regexp"
	"strings"

	"github.com/go-tab/tabf"
)

var (
	formulaSheetRef = regexp.MustCompile(`(?:'((?:[^']|'')*)'|([A-Za-z0-9_\p{Han}]+))!`)
	simpleSheetName = regexp.MustCompile(`^[A-Za-z0-9_\p{Han}]+$`)
)

// rewriteFormula 把跨表公式里的原始工作表名换成 Excel 清洗后的名称。
// 未知引用保持原样并写入报告，避免静默产出错误公式。
func rewriteFormula(formula string, nameMap map[string]string, report *tabf.ConvertReport, path string) string {
	formula = strings.TrimPrefix(strings.TrimSpace(formula), "=")
	return formulaSheetRef.ReplaceAllStringFunc(formula, func(match string) string {
		groups := formulaSheetRef.FindStringSubmatch(match)
		quoted := strings.HasPrefix(match, "'")
		original := groups[2]
		if quoted {
			original = strings.ReplaceAll(groups[1], "''", "'")
		}
		replacement, exists := nameMap[strings.ToLower(original)]
		if !exists {
			report.Add("XLSX_EXTERNAL_SHEET_REF", path, "公式引用了未知工作表: "+original)
			return match
		}
		return quoteSheetName(replacement) + "!"
	})
}

func quoteSheetName(name string) string {
	if simpleSheetName.MatchString(name) {
		return name
	}
	return "'" + strings.ReplaceAll(name, "'", "''") + "'"
}
