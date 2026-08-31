package main

import (
	"strings"

	"github.com/bytedance/sonic"
)

const (
	t751  = "7.5.1"
	t752  = "7.5.2"
	t754  = "7.5.4"
	t755  = "7.5.5"
	t756  = "7.5.6"
	t7571 = "7.5.7.1"
	t7572 = "7.5.7.2"
	t7573 = "7.5.7.3"
	t7574 = "7.5.7.4"
	t759  = "7.5.9"
	t7510 = "7.5.10"
	t7511 = "7.5.11"
	t7512 = "7.5.12"
	t7513 = "7.5.13"
	t7514 = "7.5.14"
	t7515 = "7.5.15"
	t7516 = "7.5.16"
	t7517 = "7.5.17"
	t7518 = "7.5.18"
	t7519 = "7.5.19"
	t7520 = "7.5.20"
	t7521 = "7.5.21"
	t7522 = "7.5.22"
	t7523 = "7.5.23"
)

func caseId(str string) string {
	root, err := sonic.Get([]byte(str))
	if err != nil {
		panic(err)
	}
	id, err := root.Get("CASE_ID").String()
	if err != nil {
		panic(err)
	}
	return id
}

func caseData(str string) []map[string]any {
	root, err := sonic.Get([]byte(str))
	if err != nil {
		panic(err)
	}
	data, err := root.Get("DATA").Array()
	if err != nil {
		panic(err)
	}

	dataMap := make([]map[string]any, 0, len(data))
	for _, d := range data {
		dataMap = append(dataMap, d.(map[string]any))
	}
	return dataMap
}

func caseTpl(str string) string {
	if strings.Contains(str, "7_5_4_") {
		return t754
	} else if strings.Contains(str, "7_5_5_") {
		return t755
	} else if strings.Contains(str, "7_5_6_") {
		return t756
	} else if strings.Contains(str, "7_5_7_1_") {
		return t7571
	} else if strings.Contains(str, "7_5_7_2") {
		return t7572
	} else if strings.Contains(str, "7_5_7_3") {
		return t7573
	} else if strings.Contains(str, "7_5_7_4") {
		return t7574
	} else if strings.Contains(str, "7_5_9_") {
		return t759
	} else if strings.Contains(str, "7_5_10_") {
		return t7510
	} else if strings.Contains(str, "7_5_11") {
		return t7511
	} else if strings.Contains(str, "7_5_12") {
		return t7512
	} else if strings.Contains(str, "7_5_13_") {
		return t7513
	} else if strings.Contains(str, "7_5_14_") {
		return t7514
	} else if strings.Contains(str, "7_5_15_") {
		return t7515
	} else if strings.Contains(str, "7_5_16_") {
		return t7516
	} else if strings.Contains(str, "7_5_17") {
		return t7517
	} else if strings.Contains(str, "7_5_18_") {
		return t7518
	} else if strings.Contains(str, "7_5_19_") {
		return t7519
	} else if strings.Contains(str, "7_5_20") {
		return t7520
	} else if strings.Contains(str, "7_5_21") {
		return t7521
	} else if strings.Contains(str, "7_5_22") {
		return t7522
	} else if strings.Contains(str, "7_5_23_") {
		return t7523
	} else if strings.Contains(str, "7_5_1") {
		return t751
	} else if strings.Contains(str, "7_5_2") {
		return t752
	}
	return ""
}
