package main

import (
	"github.com/xuri/excelize/v2"
)

func render7514(log []string, dst *excelize.File) error {
	// 模板
	tpl, err := openTpl(t7514 + ".xlsx")
	if err != nil {
		return err
	}
	defer func() {
		_ = tpl.Close()
	}()

	keys := []string{
		"V_I_EVSE_TARGET",
		"V_V_EVSE_TARGET",
		"V_I_EVSE_MEASURE",
		"V_V_EVSE_MEASURE",
		"V_TRANSITION_MAX",
		"V_TRANSITION_MAX_LIMIT",
		"V_I_EVSE_SIDEB_DC",
		"V_V_EVSE_SIDEB_DC",
		"V_I_DEV_ABS",
		"V_I_DEV_ABS_LIMIT",
		"V_I_RIP_LOW",
		"V_I_RIP_LOW_LIMIT",
		"V_I_RIP_MID",
		"V_I_RIP_MID_LIMIT",
		"V_I_RIP_HIGH",
		"V_I_RIP_HIGH_LIMIT",
	}
	cols := []int{3, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19}
	nums := []int{-451, -451, -451, -449}

	for _, s := range log {
		id := caseId(s)
		data := caseData(s)

		startRow := 9
		endRow := 449
		switch id {
		case "TC_EVSE_DC_VTB_DIN_CCM_7_5_14_1":
			nums[0] = -nums[0]
			startRow = 9
			endRow = 449
		case "TC_EVSE_DC_VTB_DIN_CCM_7_5_14_2":
			nums[1] = -nums[1]
			startRow = 460
			endRow = 900
		case "TC_EVSE_DC_VTB_DIN_CCM_7_5_14_3":
			nums[2] = -nums[2]
			startRow = 911
			endRow = 1351
		case "TC_EVSE_DC_VTB_DIN_CCM_7_5_14_4":
			nums[3] = -nums[3]
			startRow = 1362
			endRow = 1802
		}

		// 赋值
		row := startRow
		for i := 0; i < len(data) && row <= endRow; i++ {
			for j, key := range keys {
				if j >= len(cols) {
					break
				}
				cell, _ := excelize.CoordinatesToCellName(cols[j], row)

				// 设置 cell 的值
				_ = tpl.SetCellValue(sheet, cell, data[i][key])
			}
			row++
		}
	}

	// 精简 sheet 页面
	start := 2 // 有内容的作为第一行
	for _, n := range nums {
		if n > 0 {
			// 存在，则增加行
			start += n
		} else {
			// 不存在，则删除行
			for i := n; i < 0; i++ {
				// 删除同一行
				_ = tpl.RemoveRow(sheet, start)
			}
		}
	}

	// 复制 sheet 页面
	err = copySheet(tpl, dst, sheet, t7514)
	if err != nil {
		return err
	}
	return nil
}
