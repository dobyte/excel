package excel_test

import (
	"fmt"
	"testing"

	"github.com/dobyte/excel"
)

type user struct {
	id   int
	name string
}

var columns = []excel.Column{
	{
		Title: "ID",
		Writer: func(rows, cols int, item any) any {
			return item.(user).id
		},
	},
	{
		Title: "姓名",
		Writer: func(rows, cols int, item any) any {
			return item.(user).name
		},
	},
}

func TestExcel_Sheet(t *testing.T) {
	excel := excel.NewExcel()

	sheet := excel.SwitchSheet("Sheet1")

	sheet.Rename("aaa")

	if err := excel.SaveFile("ccc.xlsx"); err != nil {
		t.Fatal(err)
	}
}

func TestExcel_Append(t *testing.T) {
	e := excel.NewExcel()

	type item struct {
		id   int
		name string
	}

	sheet := e.SwitchSheet("Sheet1", []excel.Column{
		{
			Title: "ID",
			Writer: func(rows, cols int, data any) any {
				return data.(item).id
			},
		},
		{
			Title: "姓名",
			Writer: func(rows, cols int, data any) any {
				return data.(item).name
			},
		},
	})

	_, err := sheet.Write(excel.Append, item{
		id:   1,
		name: "张三",
	}, item{
		id:   2,
		name: "李四",
	})
	if err != nil {
		t.Fatal(err)
	}

	if err = e.SaveFile("ddd.xlsx"); err != nil {
		t.Fatal(err)
	}
}

func TestExcel_Append2(t *testing.T) {
	e, err := excel.OpenExcel("ddd.xlsx")
	if err != nil {
		t.Fatal(err)
	}

	sheet := e.SwitchSheet("Sheet1")

	list := make([]any, 0, 1000)
	for i := 1; i <= 1000; i++ {
		list = append(list, user{
			id:   i,
			name: fmt.Sprintf("name-%d", i),
		})
	}

	if _, err := sheet.Write(excel.Append, list...); err != nil {
		t.Fatal(err)
	}

	if err = e.SaveFile("fff.xlsx"); err != nil {
		t.Fatal(err)
	}
}

func TestExcel_DeleteSheet(t *testing.T) {
	excel := excel.NewExcel()

	sheet := excel.SwitchSheet("bbb")

	excel.DeleteSheet(sheet.Name())

	sheet.Rename("ccc")

	excel.SaveFile("abcd.xlsx")
}

func TestSheet_Insert(t *testing.T) {
	excel, err := excel.OpenExcel("ddd.xlsx")
	if err != nil {
		t.Fatal(err)
	}

	sheet := excel.SwitchSheet("Sheet1", columns)

	rows, err := sheet.Insert(2, user{
		id:   3,
		name: "王五",
	}, user{
		id:   4,
		name: "赵六",
	})
	if err != nil {
		t.Fatal(err)
	}

	t.Log(rows == 2)

	if err = excel.SaveFile(); err != nil {
		t.Fatal(err)
	}
}
