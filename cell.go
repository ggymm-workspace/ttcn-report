package main

import (
	_ "image/png"

	"image"
	"sort"
	"strings"

	"github.com/xuri/excelize/v2"
)

func setCell(tpl *excelize.File, params map[string]string) error {
	rows, err := tpl.GetRows(sheet)
	if err != nil {
		return err
	}

	// 标签按长度降序排列，保证匹配时优先命中更精确的标签。
	// 例如 "1_A_参数_1" 同时是 "1_A_参数_10" 的前缀，若按 map 的随机顺序
	// 使用 strings.Contains 匹配，多位数参数会被短标签覆盖，导致每次
	// 生成的报表内容都不一样。长度相同时按字典序排序，保证结果稳定。
	labels := make([]string, 0, len(params))
	for label := range params {
		labels = append(labels, label)
	}
	sort.Slice(labels, func(i, j int) bool {
		if len(labels[i]) != len(labels[j]) {
			return len(labels[i]) > len(labels[j])
		}
		return labels[i] < labels[j]
	})

	// 缓存已转换的样式，避免为相同样式的单元格重复创建
	styleCache := make(map[int]int)

	for i := range rows {
		for j := range rows[i] {
			cell, _ := excelize.CoordinatesToCellName(j+1, i+1)
			origin, _ := tpl.GetCellValue(sheet, cell)

			// 只取匹配到的最长标签，避免一个短标签同时命中多个单元格
			label := ""
			for _, candidate := range labels {
				if strings.Contains(origin, candidate) {
					label = candidate
					break
				}
			}
			if label == "" {
				continue
			}

			value := params[label]

			// 处理图片
			if strings.HasSuffix(label, "_图片") {
				if len(value) == 0 || !exists(value) {
					// 如果图片地址为空
					// 如果图片文件不存在，则不执行后续的逻辑
					continue
				}
				err = tpl.SetCellValue(sheet, cell, "") // 清空文字
				if err != nil {
					return err
				}

				// 获取图片尺寸
				width, height := imageCellSize(value)

				// 更新单元格尺寸
				err = updateImageCellSize(tpl, j+1, i+1, width, height)
				if err != nil {
					return err
				}

				// 添加图片
				err = tpl.AddPicture(sheet, cell, value, &excelize.GraphicOptions{
					AutoFit: true,
				})
				if err != nil {
					return err
				}
			} else {
				err = tpl.SetCellValue(sheet, cell, value)
				if err != nil {
					return err
				}

				// 设置单元格字体为 Arial
				if err = setCellStyle(tpl, cell, styleCache); err != nil {
					return err
				}
			}
		}
	}
	return nil
}

func setCellStyle(tpl *excelize.File, cell string, styleCache map[int]int) error {
	styleId, err := tpl.GetCellStyle(sheet, cell)
	if err != nil {
		return err
	}

	newStyleId, ok := styleCache[styleId]
	if !ok {
		style, err1 := tpl.GetStyle(styleId)
		if err1 != nil {
			return err1
		}
		if style == nil {
			style = new(excelize.Style)
		}
		if style.Font == nil {
			style.Font = new(excelize.Font)
		}
		style.Font.Family = "Arial"
		newStyleId, err1 = tpl.NewStyle(style)
		if err1 != nil {
			return err1
		}
		styleCache[styleId] = newStyleId
	}

	return tpl.SetCellStyle(sheet, cell, cell, newStyleId)
}

func imageCellSize(p string) (float64, float64) {
	f := open(p)
	defer func() {
		_ = f.Close()
	}()
	c, _, err := image.DecodeConfig(f)
	if err != nil {
		return 100, 100
	}

	w := float64(c.Width) * 1.5
	h := float64(c.Height) * 1.5

	cellWidth := (w - 0.5) / 8.0
	if cellWidth < 0 {
		cellWidth = 0
	}
	cellHeight := h * 3.4 / 4.0

	// 返回单元格实际宽和高
	return min(cellWidth, 255), min(cellHeight, 409)
}

func updateImageCellSize(tpl *excelize.File, col, row int, width, height float64) error {
	ranges := make([]int, 0)
	mergeCells, _ := tpl.GetMergeCells(sheet)
	for _, cell := range mergeCells {
		startCol, startRow, err := excelize.CellNameToCoordinates(cell.GetStartAxis())
		if err != nil {
			continue
		}
		endCol, endRow, err := excelize.CellNameToCoordinates(cell.GetEndAxis())
		if err != nil {
			continue
		}
		if col >= startCol && col <= endCol && row >= startRow && row <= endRow {
			ranges = []int{startCol, startRow, endCol, endRow}
		}
	}

	startCol, startRow, endCol, endRow := col, row, col, row
	if len(ranges) == 4 {
		startCol, startRow, endCol, endRow = ranges[0], ranges[1], ranges[2], ranges[3]
	}

	// 设置宽度
	colCount := endCol - startCol + 1
	if colCount > 1 {
		width = width / float64(colCount)
		if width < 0 {
			width = 0
		}
		for c := startCol; c <= endCol; c++ {
			name, err := excelize.ColumnNumberToName(c)
			if err != nil {
				return err
			}
			if err = tpl.SetColWidth(sheet, name, name, width); err != nil {
				return err
			}
		}
	} else {
		colName, err := excelize.ColumnNumberToName(col)
		if err != nil {
			return err
		}
		if err = tpl.SetColWidth(sheet, colName, colName, width); err != nil {
			return err
		}
	}

	// 设置高度
	rowCount := endRow - startRow + 1
	if rowCount > 1 {
		height = height / float64(rowCount)
		if height < 0 {
			height = 0
		}
		for r := startRow; r <= endRow; r++ {
			if err := tpl.SetRowHeight(sheet, r, height); err != nil {
				return err
			}
		}
	} else {
		if err := tpl.SetRowHeight(sheet, row, height); err != nil {
			return err
		}
	}
	return nil
}
