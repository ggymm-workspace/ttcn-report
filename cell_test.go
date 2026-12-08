package main

import (
	"testing"

	"github.com/xuri/excelize/v2"
)

// TestSetCellLongestLabelMatch 验证单元格标签匹配时优先命中更精确（更长）的标签。
// "xxx_参数_1" 是 "xxx_参数_10" 的前缀，旧实现用 strings.Contains 逐标签匹配，
// 命中哪个标签取决于 map 的随机遍历顺序，导致每次生成的结果不一致。
func TestSetCellLongestLabelMatch(t *testing.T) {
	tpl := excelize.NewFile()
	defer func() {
		_ = tpl.Close()
	}()

	cells := map[string]string{
		"A1": "1_A_参数_1",
		"A2": "1_A_参数_10",
		"A3": "1_A_参数_11",
		"A4": "1_A_参数_18",
		"A5": "前缀文本 1_A_参数_10 后缀文本",
	}
	for cell, label := range cells {
		if err := tpl.SetCellValue(sheet, cell, label); err != nil {
			t.Fatalf("set template cell %s: %v", cell, err)
		}
	}

	params := map[string]string{
		"1_A_参数_1":  "TARGET",
		"1_A_参数_10": "V10",
		"1_A_参数_11": "V11",
		"1_A_参数_18": "V18",
	}

	wants := map[string]string{
		"A1": "TARGET",
		"A2": "V10",
		"A3": "V11",
		"A4": "V18",
		"A5": "V10",
	}

	// 多跑几轮，放大旧实现中 map 遍历顺序带来的随机性
	for n := range 50 {
		if err := setCell(tpl, params); err != nil {
			t.Fatalf("setCell: %v", err)
		}

		for cell, want := range wants {
			got, err := tpl.GetCellValue(sheet, cell)
			if err != nil {
				t.Fatalf("get cell %s: %v", cell, err)
			}
			if got != want {
				t.Fatalf("round %d: cell %s = %q, want %q", n, cell, got, want)
			}
		}
	}
}
