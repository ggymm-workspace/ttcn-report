package main

import (
	"testing"
)

func Test_Regex764(t *testing.T) {
	str := "TC_EVSE_DC_VTB_DIN_7_5_6_TP6_PartA"

	t.Logf("%+v", regex756.FindStringSubmatch(str))
}
