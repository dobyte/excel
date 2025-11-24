package excel

import (
	"errors"
)

const (
	Overwrite WriteMode = iota + 1 // 覆盖写
	Rewrite                        // 重新写
	Append                         // 追加写
)

var (
	SheetNotExists  = errors.New("the sheet is not exists")
	SheetRowInvalid = errors.New("the row must be greater than 1")
)

type WriteMode int

type Column struct {
	Title  string                            // 列标题
	Type   string                            // 列类型
	Width  float64                           // 列宽度
	Writer func(row, col int, item any) any  // 写入器(row,col均从1开始)
	Reader func(row, col int, item any) bool // 读取器(row,col均从1开始)
}

type Sheet struct {
	excel   *Excel
	name    string
	columns []Column
}

func newSheet(excel *Excel, name string, columns ...[]Column) *Sheet {
	excel.file.NewSheet(name)

	ins := &Sheet{excel: excel, name: name}

	if len(columns) > 0 {
		ins.columns = columns[0]
	}

	return ins
}

// Name 获取sheet名称
func (s *Sheet) Name() string {
	return s.name
}

// Rename 重命名
func (s *Sheet) Rename(name string) (err error) {
	if err = s.check(); err != nil {
		return
	}

	if name == s.name {
		return
	}

	s.excel.file.SetSheetName(s.name, name)
	s.excel.sheets.Delete(s.name)
	s.excel.sheets.Store(name, s)
	s.name = name

	return
}

// Flush 清空当前sheet
func (s *Sheet) Flush() (err error) {
	if err = s.check(); err != nil {
		return
	}

	s.excel.file.DeleteSheet(s.name)
	s.excel.file.NewSheet(s.name)

	return
}

// Read 读取数据
func (s *Sheet) Read() (err error) {
	if err = s.check(); err != nil {
		return
	}

	cursor, err := s.excel.file.Rows(s.name)
	if err != nil {
		return
	}

	row := 0
	for cursor.Next() {
		if row == 0 {
			has, err := s.HasColumnTitle()
			if err != nil {
				return err
			}

			if has {
				continue
			}
		}

		columns, err := cursor.Columns()
		if err != nil {
			return err
		}

		for col := range s.columns {
			if s.columns[col].Reader != nil {
				var value any
				if col <= len(columns) {
					value = columns[col]
				}

				if !s.columns[col].Reader(row, col+1, value) {
					goto OVER
				}
			}
		}

		row++
	}

OVER:
	return
}

// Write 写入数据
func (s *Sheet) Write(mode WriteMode, data ...any) (rows int, err error) {
	if err = s.check(); err != nil {
		return
	}

	if len(data) == 0 {
		return
	}

	switch mode {
	case Overwrite:
		return s.writeAt(1, data)
	case Rewrite:
		s.excel.file.DeleteSheet(s.name)
		s.excel.file.NewSheet(s.name)
		return s.writeAt(1, data)
	case Append:
		total, err := s.totalRows()
		if err != nil {
			return 0, err
		}
		return s.writeAt(total+1, data)
	}

	return
}

// Insert 插入数据
func (s *Sheet) Insert(row int, data ...any) (rows int, err error) {
	if err = s.check(); err != nil {
		return
	}

	if row < 1 {
		return 0, SheetRowInvalid
	}

	if len(data) == 0 {
		return
	}

	if err = s.excel.file.InsertRows(s.name, row, len(data)); err != nil {
		return
	}

	return s.writeAt(row, data)
}

// RemoveRows 移除行
func (s *Sheet) RemoveRows(row, total int) (rows int, err error) {
	if err = s.check(); err != nil {
		return
	}

	if row < 1 || total < 0 {
		return
	}

	for range total {
		if err = s.excel.file.RemoveRow(s.name, row); err != nil {
			return
		}

		rows++
	}

	return
}

// RemoveCols 移除列
func (s *Sheet) RemoveCols(col, total int) (cols int, err error) {
	if err = s.check(); err != nil {
		return
	}

	if col < 1 || total < 0 {
		return
	}

	for range total {
		if err = s.excel.file.RemoveCol(s.name, convToCol(col-1)); err != nil {
			return
		}

		cols++
	}

	return
}

// SetColumnTitle 写入列标题
func (s *Sheet) SetColumnTitle() (err error) {
	if err = s.check(); err != nil {
		return
	}

	ignore := true
	for i := range s.columns {
		if s.columns[i].Title != "" {
			ignore = false
			break
		}
	}

	if ignore {
		return
	}

	has, err := s.HasColumnTitle()
	if err != nil || has {
		return
	}

	if err = s.excel.file.InsertRows(s.name, 1, 1); err != nil {
		return
	}

	for i := range s.columns {
		axis := convToAxis(1, i)

		if err = s.excel.file.SetCellValue(s.name, axis, s.columns[i].Title); err != nil {
			return
		}

		if styleId := s.excel.defaultColumnTitleStyle(); styleId > 0 {
			_ = s.excel.file.SetCellStyle(s.name, axis, axis, styleId)
		}
	}

	return
}

// HasColumnTitle 检测是否存在列标题
func (s *Sheet) HasColumnTitle() (has bool, err error) {
	if err = s.check(); err != nil {
		return
	}

	has = true
	for i := range s.columns {
		value, err := s.excel.file.GetCellValue(s.name, convToAxis(1, i))
		if err != nil {
			return false, err
		}

		if s.columns[i].Title != value {
			return false, nil
		}
	}

	return
}

// SetColumnStyle 设置列样式
func (s *Sheet) SetColumnStyle() (err error) {
	if err = s.check(); err != nil {
		return
	}

	for i := range s.columns {
		if s.columns[i].Width > 0 {
			col := convToCol(i)

			if err = s.excel.file.SetColWidth(s.name, col, col, s.columns[i].Width); err != nil {
				break
			}
		}
	}

	return
}

// TotalRows 获取总共行数
func (s *Sheet) TotalRows() (rows int, err error) {
	if err = s.check(); err != nil {
		return
	}

	return s.totalRows()
}

// Delete 删除当前sheet
func (s *Sheet) Delete() (err error) {
	if err = s.check(); err != nil {
		return
	}

	s.excel.file.DeleteSheet(s.name)
	s.name = ""

	return
}

// 获取总共行数
func (s *Sheet) totalRows() (rows int, err error) {
	cursor, err := s.excel.file.Rows(s.name)
	if err != nil {
		return
	}

	for cursor.Next() {
		rows++
	}

	return
}

// 从某一行开始重写
func (s *Sheet) writeAt(row int, data []any) (rows int, err error) {
	for i := range data {
		for col := range s.columns {
			if s.columns[col].Writer == nil {
				continue
			}

			if err = s.excel.file.SetCellValue(s.name, convToAxis(row, col), s.columns[col].Writer(row, col+1, data[i])); err != nil {
				return
			}
		}

		row++
		rows++
	}

	return
}

// 检测对象是否存在
func (s *Sheet) check() error {
	if s.name == "" {
		return SheetNotExists
	}

	return nil
}
