package main

import (
	"bufio"
	"flag"
	"fmt"
	"os"
	"path/filepath"
	"runtime"
	"strings"

	"github.com/xuri/excelize/v2"
)

var (
	img   = map[string]string{}
	body  = map[string]string{}
	logs  = map[string][]string{}
	sheet = "Sheet1"
)

func init() {
	// 获取工作目录
	exe, err := os.Executable()
	if err != nil {
		panic(err)
	}
	dir := filepath.Dir(exe)
	base := filepath.Base(exe)
	if strings.HasPrefix(exe, os.TempDir()) ||
		strings.HasPrefix(base, "___") {
		_, filename, _, ok := runtime.Caller(0)
		if ok {
			dir = filepath.Dir(filename)
		}
	}

	// 设置工作目录
	err = os.Chdir(dir)
	if err != nil {
		panic(err)
	}
}

func main() {
	var in, out string
	flag.StringVar(&in, "i", "", "日志文件路径")
	flag.StringVar(&out, "o", "", "日志文件路径")
	flag.Parse()

	if len(in) == 0 {
		os.Exit(-1)
	}
	if len(out) == 0 {
		os.Exit(-1)
	}
	_ = os.Remove(out)

	// 打开文件
	src := open(in)
	dst := excelize.NewFile()
	defer func() {
		_ = src.Close()

		// 保存并关闭文件
		_ = dst.SaveAs(out)
		_ = dst.Close()
	}()

	// 按行解析
	scanner := bufio.NewScanner(src)

	// 设置缓冲区
	buf := make([]byte, 0, 64*1024)
	scanner.Buffer(buf, 10*1024*1024)
	for scanner.Scan() {
		text := scanner.Text()
		if len(text) <= 16 {
			continue
		}

		text = text[16:]
		if len(text) <= 9 {
			continue
		}
		if strings.HasPrefix(text, `"[LOG_ID:`) {
			text = text[9:]

			// 获取 LOG_ID 和 JSON 字符串
			var (
				i = 0
				l = len(text)
			)
			for i < l {
				if text[i] == ']' {
					break
				}
				i++
			}
			if i == 0 || text[l-1:] != `"` {
				continue
			}

			// 获取对应模板
			id := text[:i]
			tpl := caseTpl(id)

			// 获取日志内容
			str := text[i+1 : l-1]
			str = strings.Replace(str, `\"`, `"`, -1)   // 移除额外的转义字符
			str = strings.Replace(str, `\\"`, `\"`, -1) // 移除额外的转义字符

			if len(str) == 0 || len(tpl) == 0 {
				continue
			}
			logs[tpl] = append(logs[tpl], str)
		} else if strings.HasPrefix(text, `"[IMG_ID:`) {
			// 获取 IMG_ID 和 图片 路径
			text = text[9:]
			var (
				i = 1
				l = len(text)
			)
			for i < l {
				if text[i] == ']' {
					break
				}
				i++
			}

			// 获取 ID
			id := text[:i]

			str := text[i+2 : len(text)-1]

			if len(id) == 0 || len(str) == 0 {
				continue
			}
			img[id] = str
		} else if strings.HasPrefix(text, `"[BODY_ID:`) {
			// 获取 BODY_ID 和 内容 字符串
			var (
				i = 1
				l = len(text)
			)
			for i < l {
				if text[i] == '"' {
					break
				}
				i++
			}

			// 获取 ID
			id := text[1:i]

			// 获取 内容
			str := text[i+1:]

			if len(id) == 0 || len(str) == 0 {
				continue
			}
			body[id] = str
		}
	}
	err := scanner.Err()
	if err != nil {
		panic(err)
	}

	// 遍历统计结果
	// 生成 excel 文件
	for k, log := range logs {
		switch k {
		case t751:
			err = render751(log, dst)
		case t752:
			err = render752(log, dst)
		case t754:
			err = render754(log, dst)
		case t755:
			err = render755(log, dst)
		case t756:
			err = render756(log, dst)
		case t7571:
			err = render7571(log, dst)
		case t7572:
			err = render7572(log, dst)
		case t7573:
			err = render7573(log, dst)
		case t7574:
			err = render7574(log, dst)
		case t759:
			err = render759(log, dst)
		case t7510:
			err = render7510(log, dst) // TODO: 未完成
		case t7511:
			err = render7511(log, dst)
		case t7512:
			err = render7512(log, dst)
		case t7513:
			err = render7513(log, dst)
		case t7514:
			err = render7514(log, dst)
		case t7515:
			err = render7515(log, dst)
		case t7516:
			err = render7516(log, dst)
		case t7517:
			err = render7517(log, dst)
		case t7518:
			err = render7518(log, dst) // TODO: 未完成
		case t7519:
			err = render7519(log, dst)
		case t7520:
			err = render7520(log, dst)
		case t7521:
			err = render7521(log, dst)
		case t7522:
			err = render7522(log, dst) // TODO: 未完成
		case t7523:
			err = render7523(log, dst) // TODO: 未完成
		}
		if err != nil {
			fmt.Printf("[error] render %s error: %s\n", k, err)
		}
	}
}
