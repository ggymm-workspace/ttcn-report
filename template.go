package main

import (
	"bytes"
	"embed"

	"github.com/xuri/excelize/v2"
)

//go:embed 7.5.1.xlsx
//go:embed 7.5.2.xlsx
//go:embed 7.5.4.xlsx
//go:embed 7.5.5.xlsx
//go:embed 7.5.6.xlsx
//go:embed 7.5.7.1.xlsx
//go:embed 7.5.7.2.xlsx
//go:embed 7.5.7.3.xlsx
//go:embed 7.5.7.4.xlsx
//go:embed 7.5.9.xlsx
//go:embed 7.5.11.xlsx
//go:embed 7.5.12.xlsx
//go:embed 7.5.13.xlsx
//go:embed 7.5.14.xlsx
//go:embed 7.5.15.xlsx
//go:embed 7.5.16.xlsx
//go:embed 7.5.17.xlsx
//go:embed 7.5.19.xlsx
//go:embed 7.5.20.xlsx
//go:embed 7.5.21.xlsx
var templates embed.FS

func openTpl(filename string) (*excelize.File, error) {
	data, err := templates.ReadFile(filename)
	if err != nil {
		panic(err)
	}
	return excelize.OpenReader(bytes.NewReader(data))
}
