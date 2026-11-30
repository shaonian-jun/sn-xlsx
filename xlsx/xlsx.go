// Package xlsx 对 github.com/xuri/excelize/v2 做最小二次封装。
//
// 对外仅暴露 Xlsx 类型以及 New、(*Xlsx).Write、(*Xlsx).Save 三个方法；
// 底层 *excelize.File 为私有字段，调用方无法通过本包访问 excelize 的其它 API。
package xlsx

import (
	"errors"
	"fmt"
	"reflect"
	"strings"
	"sync"
	"time"

	"github.com/xuri/excelize/v2"
)

var (
	float64Type = reflect.TypeOf(float64(0))
	timeType    = reflect.TypeOf(time.Time{})
)

// Xlsx 是 excelize 工作簿的封装，内部字段不导出。
type Xlsx struct {
	mu     sync.Mutex
	file   *excelize.File
	closed bool
}

// column 描述一个导出列的元信息，属于包内实现细节。
type column struct {
	index []int
	title string
	tag   reflect.StructTag
}

// New 创建一个空白工作簿。
func New() *Xlsx {
	return &Xlsx{file: excelize.NewFile()}
}

// Write 把结构体或结构体切片写入默认工作表（从第 1 行开始）。
//
// 以下行为沿用原有实现，未做语义变更：
//   - 按字段声明顺序导出可导出字段；内嵌结构体字段不展开，留空单元格；
//   - 任一字段带 title tag 时先写一行标题，未带 title 的列标题为字段名；
//   - 任一字段带 sheet tag 时重命名默认工作表；
//   - 整数/浮点统一按 float64 写入，字符串与 bool 按原类型写入；
//     time.Time 按 "2006-01-02 15:04:05" 或 format tag 指定的 Java 风格
//     布局写为文本；结构体、切片、指针、接口等类型留空单元格；
//   - nil、nil 指针、空切片不写入任何内容。
//
// 已知限制：重复调用 Write 会重新从第 1 行写入并覆盖既有内容；
// 元素为指针的切片（如 []*Bean）会在类型检查阶段被拒绝。
// Save 之后实例已释放，再调用 Write 返回错误。
func (x *Xlsx) Write(beans any) error {
	if x == nil {
		return errors.New("xlsx: 工作簿未初始化")
	}
	x.mu.Lock()
	defer x.mu.Unlock()
	if x.file == nil {
		return errors.New("xlsx: 工作簿未初始化")
	}
	if x.closed {
		return errors.New("xlsx: 工作簿已保存并释放，不可再次写入")
	}

	f := x.file
	v := reflect.ValueOf(beans)
	if !v.IsValid() {
		return nil
	}
	t := v.Type()
	if t.Kind() == reflect.Ptr {
		if v.IsNil() {
			return nil
		}
		t, v = t.Elem(), v.Elem()
	}
	isSlice := t.Kind() == reflect.Slice
	if isSlice {
		if v.Len() == 0 {
			return nil
		}
		t = t.Elem()
	}
	if t.Kind() != reflect.Struct {
		return fmt.Errorf("xlsx: 待导出数据应为结构体或结构体切片，实际为 %s", t.Kind())
	}

	cols := make([]column, 0, t.NumField())
	customizedTitle := false
	sheetTag := ""
	for i := 0; i < t.NumField(); i++ {
		sf := t.Field(i)
		if sf.PkgPath != "" {
			continue
		}
		c := column{index: sf.Index, title: sf.Name, tag: sf.Tag}
		if title := sf.Tag.Get("title"); title != "" {
			c.title, customizedTitle = title, true
		}
		if sheetTag == "" {
			sheetTag = sf.Tag.Get("sheet")
		}
		cols = append(cols, c)
	}

	sheet := f.GetSheetName(0)
	if sheetTag != "" && sheet != sheetTag {
		if err := f.SetSheetName(sheet, sheetTag); err != nil {
			return err
		}
		sheet = sheetTag
	}

	row := 1
	if customizedTitle {
		for i, c := range cols {
			cell, err := excelize.CoordinatesToCellName(i+1, row)
			if err != nil {
				return err
			}
			if err := f.SetCellValue(sheet, cell, c.title); err != nil {
				return err
			}
		}
		row++
	}

	writeBean := func(bean reflect.Value) error {
		if bean.Kind() == reflect.Ptr {
			if bean.IsNil() {
				return nil
			}
			bean = bean.Elem()
		}
		for i, c := range cols {
			cell, err := excelize.CoordinatesToCellName(i+1, row)
			if err != nil {
				return err
			}
			if err := setCellValue(f, sheet, cell, bean.FieldByIndex(c.index), c.tag); err != nil {
				return err
			}
		}
		row++
		return nil
	}

	if isSlice {
		for i := 0; i < v.Len(); i++ {
			if err := writeBean(v.Index(i)); err != nil {
				return err
			}
		}
		return nil
	}
	return writeBean(v)
}

// Save 把工作簿写入 path，并释放底层 excelize 资源（含其内部临时文件清理）。
//
// Save 是终结操作：无论成功与否，调用后实例都不可再 Write 或再次 Save。
// path 扩展名必须为 excelize 支持的格式（如 .xlsx），否则返回底层错误。
func (x *Xlsx) Save(path string) error {
	if x == nil {
		return errors.New("xlsx: 工作簿未初始化")
	}
	x.mu.Lock()
	defer x.mu.Unlock()
	if x.file == nil {
		return errors.New("xlsx: 工作簿未初始化")
	}
	if x.closed {
		return errors.New("xlsx: 工作簿已保存并释放，不可再次保存")
	}
	x.closed = true
	saveErr := x.file.SaveAs(path)
	closeErr := x.file.Close()
	return errors.Join(saveErr, closeErr)
}

// setCellValue 按字段类型写入单元格。
func setCellValue(f *excelize.File, sheet, cell string, fv reflect.Value, tag reflect.StructTag) error {
	if fv.Kind() == reflect.Interface && fv.IsNil() {
		return f.SetCellValue(sheet, cell, "")
	}
	if fv.Type() == timeType {
		t := fv.Interface().(time.Time)
		layout := "2006-01-02 15:04:05"
		if javaLayout := tag.Get("format"); javaLayout != "" {
			layout = parseJavaTimeFormat(javaLayout)
		}
		return f.SetCellValue(sheet, cell, t.Format(layout))
	}

	switch fv.Kind() {
	case reflect.Int, reflect.Int8, reflect.Int16, reflect.Int32, reflect.Int64,
		reflect.Uint, reflect.Uint8, reflect.Uint16, reflect.Uint32, reflect.Uint64,
		reflect.Float32, reflect.Float64:
		return f.SetCellValue(sheet, cell, fv.Convert(float64Type).Float())
	case reflect.String:
		return f.SetCellValue(sheet, cell, fv.String())
	case reflect.Bool:
		return f.SetCellValue(sheet, cell, fv.Bool())
	default:
		// 结构体、切片、指针等类型保持空单元格。
		return nil
	}
}

// parseJavaTimeFormat 把 Java 风格时间布局转换为 Go 布局。
func parseJavaTimeFormat(layout string) string {
	return strings.NewReplacer(
		"yyyy", "2006", "yy", "06", "MM", "01", "dd", "02",
		"HH", "15", "mm", "04", "ss", "05", "SSS", "000",
	).Replace(layout)
}
