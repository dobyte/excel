package excel

import (
	"errors"
	"sync"
	"sync/atomic"

	"github.com/xuri/excelize/v2"
)

const (
	DefaultSheetName        = "Sheet1"
	defaultColumnTitleStyle = iota + 1
)

type (
	File    = excelize.File
	Options = excelize.Options
)

type Excel struct {
	file     *File
	filename string
	sheets   sync.Map
	styles   sync.Map
	status   int32
}

// NewExcel 新建一个Excel
func NewExcel() *Excel {
	return &Excel{file: excelize.NewFile()}
}

// OpenExcel 打开一个Excel
func OpenExcel(filename string, opt ...Options) (*Excel, error) {
	var (
		err error
		ins = &Excel{filename: filename, status: 1}
	)

	if ins.file, err = excelize.OpenFile(filename, opt...); err != nil {
		return nil, err
	}

	ins.recover()

	return ins, nil
}

// SwitchSheet 切换sheet
func (e *Excel) SwitchSheet(name string, columns ...[]Column) *Sheet {
	e.recover()

	if ins, has := e.sheets.Load(name); has {
		if len(columns) > 0 {
			ins.(*Sheet).columns = columns[0]
		}

		return ins.(*Sheet)
	}

	ins := newSheet(e, name, columns...)

	e.sheets.Store(name, ins)

	return ins
}

// DeleteSheet 删除sheet
func (e *Excel) DeleteSheet(name string) {
	e.recover()
	e.sheets.Delete(name)
	e.file.DeleteSheet(name)
}

// DeleteSheets 删除所有sheet
func (e *Excel) DeleteSheets() {
	e.recover()
	e.sheets.Range(func(key, ins interface{}) bool {
		_ = ins.(*Sheet).Delete()
		e.sheets.Delete(key)
		return true
	})
}

// RangeSheets 迭代所有sheet
func (e *Excel) RangeSheets(fn func(sheet Sheet)) {
	e.recover()
	e.sheets.Range(func(key, ins interface{}) bool {
		fn(ins.(Sheet))
		return true
	})
}

// TotalSheets 获取总的sheet数
func (e *Excel) TotalSheets() (total int) {
	e.recover()
	e.sheets.Range(func(key, ins interface{}) bool {
		total++
		return true
	})

	return
}

// File 原生文件操作
func (e *Excel) File() *File {
	atomic.StoreInt32(&e.status, 1)
	return e.file
}

// 恢复现场
func (e *Excel) recover() {
	if atomic.CompareAndSwapInt32(&e.status, 1, 0) {
		e.sheets = sync.Map{}
		for _, name := range e.file.GetSheetList() {
			e.sheets.Store(name, newSheet(e, name))
		}
	}
}

// SaveFile 保存文件
func (e *Excel) SaveFile(filename ...string) error {
	e.recover()

	e.sheets.Range(func(key, ins any) bool {
		_ = ins.(*Sheet).SetColumnTitle()
		_ = ins.(*Sheet).SetColumnStyle()
		return true
	})

	if _, has := e.sheets.Load(DefaultSheetName); !has && e.TotalSheets() > 0 {
		e.file.DeleteSheet(DefaultSheetName)
	}

	if len(filename) > 0 && len(filename[0]) > 0 {
		return e.file.SaveAs(filename[0])
	}

	if len(e.filename) > 0 {
		return e.file.Save()
	}

	return errors.New("no path defined for file")
}

// Close 关闭文件
func (e *Excel) Close() error {
	return e.file.Close()
}

// 默认的字段标题样式
func (e *Excel) defaultColumnTitleStyle() int {
	val, ok := e.styles.Load(defaultColumnTitleStyle)
	if ok {
		return val.(int)
	}

	styleId, err := e.file.NewStyle(&excelize.Style{
		Font:      &excelize.Font{Bold: true},
		Alignment: &excelize.Alignment{Horizontal: "center"},
	})
	if err != nil {
		return 0
	}

	e.styles.Store(defaultColumnTitleStyle, styleId)

	return styleId
}
