package xlsx

import (
	"path/filepath"
	"testing"
	"time"

	"github.com/xuri/excelize/v2"
)

type employee struct {
	Name   string    `title:"姓名"`
	Age    int       `title:"年龄" sheet:"员工表"`
	Score  float64   `title:"分数"`
	Active bool      `title:"在职"`
	Born   time.Time `title:"生日" format:"yyyy-MM-dd HH:mm:ss"`
	Extra  []byte    `title:"备注"`
}

func TestWriteThenSave(t *testing.T) {
	born := time.Date(1990, 5, 6, 7, 8, 9, 0, time.UTC)
	f := New()
	if err := f.Write([]employee{
		{Name: "张三", Age: 30, Score: 95.5, Active: true, Born: born},
		{Name: "李四", Age: 28, Score: 88, Active: false, Born: born},
	}); err != nil {
		t.Fatalf("Write: %v", err)
	}

	path := filepath.Join(t.TempDir(), "out.xlsx")
	if err := f.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	book, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatalf("OpenFile: %v", err)
	}
	defer func() { _ = book.Close() }()

	sheet := book.GetSheetName(0)
	if sheet != "员工表" {
		t.Fatalf("sheet name = %q, want %q", sheet, "员工表")
	}

	want := map[string]string{
		"A1": "姓名", "B1": "年龄", "C1": "分数", "D1": "在职", "E1": "生日", "F1": "备注",
		"A2": "张三", "B2": "30", "C2": "95.5", "E2": "1990-05-06 07:08:09", "F2": "",
		"A3": "李四", "B3": "28", "C3": "88", "E3": "1990-05-06 07:08:09",
	}
	for cell, expect := range want {
		got, err := book.GetCellValue(sheet, cell)
		if err != nil {
			t.Fatalf("GetCellValue(%s): %v", cell, err)
		}
		if got != expect {
			t.Errorf("%s = %q, want %q", cell, got, expect)
		}
	}

	for cell, expect := range map[string]string{"D2": "TRUE", "D3": "FALSE"} {
		got, err := book.GetCellValue(sheet, cell)
		if err != nil {
			t.Fatalf("GetCellValue(%s): %v", cell, err)
		}
		if got != expect {
			t.Errorf("%s = %q, want %q", cell, got, expect)
		}
	}
}

func TestWriteSingleStructDefaultTimeLayout(t *testing.T) {
	type record struct {
		When time.Time `title:"时间"`
		N    uint8     `title:"数量"`
	}

	f := New()
	if err := f.Write(record{When: time.Date(2026, 11, 30, 16, 37, 35, 0, time.UTC), N: 7}); err != nil {
		t.Fatalf("Write: %v", err)
	}
	path := filepath.Join(t.TempDir(), "single.xlsx")
	if err := f.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}

	book, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatalf("OpenFile: %v", err)
	}
	defer func() { _ = book.Close() }()

	sheet := book.GetSheetName(0)
	if sheet != "Sheet1" {
		t.Fatalf("sheet name = %q, want Sheet1", sheet)
	}
	for cell, expect := range map[string]string{
		"A1": "时间", "B1": "数量",
		"A2": "2026-11-30 16:37:35", "B2": "7",
	} {
		got, err := book.GetCellValue(sheet, cell)
		if err != nil {
			t.Fatalf("GetCellValue(%s): %v", cell, err)
		}
		if got != expect {
			t.Errorf("%s = %q, want %q", cell, got, expect)
		}
	}
}

func TestWriteEmptyAndNilWriteNothing(t *testing.T) {
	f := New()
	var nilPtr *employee
	for _, beans := range []any{nil, []employee{}, nilPtr} {
		if err := f.Write(beans); err != nil {
			t.Fatalf("Write(%v): %v", beans, err)
		}
	}

	path := filepath.Join(t.TempDir(), "empty.xlsx")
	if err := f.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}
	book, err := excelize.OpenFile(path)
	if err != nil {
		t.Fatalf("OpenFile: %v", err)
	}
	defer func() { _ = book.Close() }()

	sheet := book.GetSheetName(0)
	if sheet != "Sheet1" {
		t.Fatalf("sheet name = %q, want Sheet1", sheet)
	}
	if got, err := book.GetCellValue(sheet, "A1"); err != nil || got != "" {
		t.Fatalf("A1 = %q, err = %v, want empty", got, err)
	}
}

func TestWriteRejectsNonStruct(t *testing.T) {
	f := New()
	if err := f.Write(42); err == nil {
		t.Fatal("Write(int) 应返回错误")
	}
}

func TestSaveRejectsUnsupportedExtension(t *testing.T) {
	f := New()
	if err := f.Write(employee{Name: "张三"}); err != nil {
		t.Fatalf("Write: %v", err)
	}
	if err := f.Save(filepath.Join(t.TempDir(), "out.txt")); err == nil {
		t.Fatal("Save(.txt) 应返回错误")
	}
}

func TestSaveIsFinal(t *testing.T) {
	f := New()
	if err := f.Write(employee{Name: "张三"}); err != nil {
		t.Fatalf("Write: %v", err)
	}
	path := filepath.Join(t.TempDir(), "final.xlsx")
	if err := f.Save(path); err != nil {
		t.Fatalf("Save: %v", err)
	}
	if err := f.Write(employee{Name: "李四"}); err == nil {
		t.Error("Save 后 Write 应返回错误")
	}
	if err := f.Save(path); err == nil {
		t.Error("重复 Save 应返回错误")
	}
}
