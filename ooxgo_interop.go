// Copyright 2026-2027 肖其顿 (XIAO QI DUN)
//
// Licensed under the Apache License, Version 2.0 (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
// http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.

package ooxgo

import (
	"fmt"
	"math"
	"math/bits"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
)

// 跨格式表格与图表互转默认尺寸常量
const (
	interopDefaultColWidthPt  = 64.0
	interopDefaultRowHeightPt = 18.0
	interopDefaultFontSizePt  = 11.0
	interopDefaultChartWPt    = 360.0
	interopDefaultChartHPt    = 220.0
	interopDefaultSlideChartX = 80.0
	interopDefaultSlideChartY = 100.0
	interopDefaultSlideChartW = 480.0
	interopDefaultSlideChartH = 300.0
	interopClampTriggerRows   = 1024
	interopClampTriggerCols   = 256
	interopClampTriggerCells  = 65536
	interopMaxTableCells      = 262144
)

// InteropOptions 控制跨格式表格与图表互转时的样式、边框、合并、公式与防OOM单表单元格数上限（MaxCells为0采用防OOM默认值262144，负值表示不限）
type InteropOptions struct {
	ExcludeStyles  bool
	ExcludeBorders bool
	ExcludeMerges  bool
	CopyFormulas   bool
	MaxCells       int64
}

// interopMergeAnchor 描述裁剪至目标选区后的单个合并单元格跨度与归属信息
type interopMergeAnchor struct {
	rowSpan int
	colSpan int
	isHead  bool
	isBody  bool
	headRow int
	headCol int
}

// interopWordGridPlacement 描述WordTable解析后单个逻辑头格在二维网格中的定位与跨度
type interopWordGridPlacement struct {
	row        int
	col        int
	rowSpan    int
	colSpan    int
	cell       *WordTableCell
	hasContent bool
}

// interopWordGridSlot 描述WordTable展开为规范矩形网格后的单个单元格槽位
type interopWordGridSlot struct {
	cell    *WordTableCell
	isHead  bool
	isBody  bool
	rowSpan int
	colSpan int
	headRow int
	headCol int
}

// interopCellKey 标识表格互转稀疏映射中的局部行列键
type interopCellKey struct {
	row int
	col int
}

// interopColSpan 描述单行内连续被占用的半开列区间[start,end)
type interopColSpan struct {
	start int
	end   int
}

// CopySheetRangeToWordTable 将Excel工作表指定选区转换为原生WordTable
// 入参: sheet 源工作表指针, rng 0基单元格选区, opts 可选互转配置
// 返回: *WordTable 转换后的Word表格指针, error 参数或选区错误
func CopySheetRangeToWordTable(sheet *Sheet, rng CellRange, opts ...InteropOptions) (*WordTable, error) {
	if sheet == nil {
		return nil, ErrNilArgument
	}
	opt := interopResolveOptions(opts)
	r0, c0, r1, c1, err := interopClampRangeToSheet(sheet, rng, opt)
	if err != nil {
		return nil, err
	}
	nRows := r1 - r0 + 1
	nCols := c1 - c0 + 1
	var merges map[interopCellKey]interopMergeAnchor
	if !opt.ExcludeMerges {
		merges = interopBuildSheetMergeGrid(sheet, r0, c0, r1, c1)
	}
	defColW := sheet.DefaultColWidth
	if defColW <= 0 {
		defColW = interopDefaultColWidthPt
	}
	defRowH := sheet.DefaultRowHeight
	if defRowH <= 0 {
		defRowH = interopDefaultRowHeightPt
	}
	colWidths := make([]float64, nCols)
	totalW := 0.0
	for c := 0; c < nCols; c++ {
		w := xlsxEffectiveColWidthPt(sheet, c0+c, defColW)
		if w <= 0 {
			w = defColW
		}
		colWidths[c] = w
		totalW += w
	}
	rows := make([]WordTableRow, nRows)
	for r := 0; r < nRows; r++ {
		srcR := r0 + r
		rowH := xlsxEffectiveRowHeightPt(sheet, srcR, defRowH)
		if rowH <= 0 {
			rowH = defRowH
		}
		wRow := WordTableRow{
			Height: rowH,
		}
		for c := 0; c < nCols; {
			srcC := c0 + c
			spanC := 1
			spanR := 1
			vMergeCont := false
			headR := r
			headC := c
			headSpanR := 1
			if merges != nil {
				if m, ok := merges[interopCellKey{row: r, col: c}]; ok {
					if m.isBody && m.headRow == r {
						c++
						continue
					}
					if m.isHead {
						spanC = max(m.colSpan, 1)
						spanR = max(m.rowSpan, 1)
						headSpanR = spanR
					} else if m.isBody && m.headCol == c {
						if hm, hok := merges[interopCellKey{row: m.headRow, col: m.headCol}]; hok && hm.isHead {
							spanC = max(hm.colSpan, 1)
							headR = m.headRow
							headC = m.headCol
							headSpanR = max(hm.rowSpan, 1)
							vMergeCont = true
						} else {
							c++
							continue
						}
					} else if m.isBody {
						c++
						continue
					}
				}
			}
			cellW := 0.0
			for dc := 0; dc < spanC && c+dc < nCols; dc++ {
				cellW += colWidths[c+dc]
			}
			cell := sheet.Cell(srcR, srcC)
			st := sheet.effectiveCellStyle(srcR, srcC)
			var headSt *CellStyle
			if vMergeCont {
				headSt = sheet.effectiveCellStyle(r0+headR, c0+headC)
			}
			wCell := WordTableCell{
				Width:          cellW,
				WidthType:      "dxa",
				ColSpan:        spanC,
				RowSpan:        spanR,
				VMergeContinue: vMergeCont,
				Padding:        [4]float64{2.5, 4.0, 2.5, 4.0},
				HasPadding:     [4]bool{true, true, true, true},
			}
			if !opt.ExcludeStyles {
				vaSrc := st
				if vaSrc == nil || strings.TrimSpace(vaSrc.VerticalAlign) == "" {
					vaSrc = headSt
				}
				if vaSrc != nil {
					wCell.VerticalAlign = interopExcelVAlignToWord(vaSrc.VerticalAlign)
				}
				applySheetFill := func(fillSt *CellStyle) bool {
					if fillSt == nil {
						return false
					}
					fp, ok := xlsxMakeCellFillPaint(gfxgo.RectXYWH(0, 0, cellW, rowH), fillSt.GradientFill, fillSt.FillPattern, fillSt.FillColor, fillSt.FillBackgroundColor, false)
					if !ok {
						return false
					}
					wCell.ShadingPaint = &fp
					if fillSt.FillColor != nil {
						fc := *fillSt.FillColor
						wCell.Shading = &fc
					} else if fillSt.GradientFill != nil && len(fillSt.GradientFill.Stops) > 0 {
						fc := fillSt.GradientFill.Stops[0].Color
						wCell.Shading = &fc
					}
					return true
				}
				if !applySheetFill(st) && headSt != nil {
					applySheetFill(headSt)
				}
			}
			if !opt.ExcludeBorders {
				applyBorder := func(b int, cb *CellBorder) bool {
					if cb == nil {
						return false
					}
					sty := strings.ToLower(strings.TrimSpace(cb.Style))
					if sty == "" || sty == "none" {
						return false
					}
					col := gfxgo.Black
					if cb.Color != nil {
						col = *cb.Color
					}
					bw, dash, _ := xlsxBorderStrokeSpec(sty, 1.0)
					wCell.Borders[b] = &SceneStroke{Paint: SolidScenePaint(col), Width: bw, Dash: dash}
					wCell.ExplicitBorders[b] = true
					wCell.BorderStyles[b] = interopExcelBorderStyleToWord(sty)
					return true
				}
				isLastMergeRow := !vMergeCont || r == headR+headSpanR-1
				var rightEdgeSt *CellStyle
				if spanC > 1 && c+spanC-1 < nCols {
					rightEdgeSt = sheet.effectiveCellStyle(srcR, c0+c+spanC-1)
				}
				for b := 0; b < 4; b++ {
					var cb *CellBorder
					if b == 1 && rightEdgeSt != nil && rightEdgeSt.Borders[1] != nil {
						cb = rightEdgeSt.Borders[1]
					} else if st != nil {
						cb = st.Borders[b]
					}
					if applyBorder(b, cb) {
						continue
					}
					if headSt != nil && (b == 1 || b == 3 || (b == 2 && isLastMergeRow)) {
						var hcb *CellBorder
						if b == 1 && spanC > 1 && headC+spanC-1 < nCols {
							if hre := sheet.effectiveCellStyle(r0+headR, c0+headC+spanC-1); hre != nil && hre.Borders[1] != nil {
								hcb = hre.Borders[1]
							}
						}
						if hcb == nil {
							hcb = headSt.Borders[b]
						}
						applyBorder(b, hcb)
					}
				}
				if st != nil {
					if cb := st.Diagonal; cb != nil {
						if sty := strings.ToLower(strings.TrimSpace(cb.Style)); sty != "" && sty != "none" {
							col := gfxgo.Black
							if cb.Color != nil {
								col = *cb.Color
							}
							bw, dash, _ := xlsxBorderStrokeSpec(sty, 1.0)
							stroke := &SceneStroke{Paint: SolidScenePaint(col), Width: bw, Dash: dash}
							bs := interopExcelBorderStyleToWord(sty)
							if st.DiagonalDown {
								wCell.DiagTLBR = cloneSceneStrokePtr(stroke)
								wCell.DiagTLBRStyle = bs
							}
							if st.DiagonalUp {
								wCell.DiagBLTR = cloneSceneStrokePtr(stroke)
								wCell.DiagBLTRStyle = bs
							}
						}
					}
				}
			}
			if !vMergeCont {
				wCell.Blocks = interopBuildWordCellBlocks(sheet, cell, st, opt)
			} else {
				wCell.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{}}}
			}
			wRow.Cells = append(wRow.Cells, wCell)
			c += spanC
		}
		rows[r] = wRow
	}
	return &WordTable{
		ColWidths:         colWidths,
		Rows:              rows,
		Width:             totalW,
		WidthType:         "dxa",
		LayoutFixed:       true,
		HasLayout:         true,
		DefaultPadding:    [4]float64{2.5, 4.0, 2.5, 4.0},
		HasDefaultPadding: [4]bool{true, true, true, true},
	}, nil
}

// CopySheetRangeToSlideTable 将Excel工作表指定选区转换为原生SlideTable
// 入参: sheet 源工作表指针, rng 0基单元格选区, opts 可选互转配置
// 返回: *SlideTable 转换后的幻灯片表格指针, error 参数或选区错误
func CopySheetRangeToSlideTable(sheet *Sheet, rng CellRange, opts ...InteropOptions) (*SlideTable, error) {
	if sheet == nil {
		return nil, ErrNilArgument
	}
	opt := interopResolveOptions(opts)
	r0, c0, r1, c1, err := interopClampRangeToSheet(sheet, rng, opt)
	if err != nil {
		return nil, err
	}
	nRows := r1 - r0 + 1
	nCols := c1 - c0 + 1
	var merges map[interopCellKey]interopMergeAnchor
	if !opt.ExcludeMerges {
		merges = interopBuildSheetMergeGrid(sheet, r0, c0, r1, c1)
	}
	defColW := sheet.DefaultColWidth
	if defColW <= 0 {
		defColW = interopDefaultColWidthPt
	}
	defRowH := sheet.DefaultRowHeight
	if defRowH <= 0 {
		defRowH = interopDefaultRowHeightPt
	}
	colWidths := make([]float64, nCols)
	rowHeights := make([]float64, nRows)
	for c := 0; c < nCols; c++ {
		w := xlsxEffectiveColWidthPt(sheet, c0+c, defColW)
		if w <= 0 {
			w = defColW
		}
		colWidths[c] = w
	}
	for r := 0; r < nRows; r++ {
		h := xlsxEffectiveRowHeightPt(sheet, r0+r, defRowH)
		if h <= 0 {
			h = defRowH
		}
		rowHeights[r] = h
	}
	rows := make([][]SlideTableCell, nRows)
	for r := 0; r < nRows; r++ {
		srcR := r0 + r
		rows[r] = make([]SlideTableCell, nCols)
		for c := 0; c < nCols; c++ {
			srcC := c0 + c
			var m interopMergeAnchor
			if merges != nil {
				m = merges[interopCellKey{row: r, col: c}]
			}
			if m.isBody {
				rows[r][c] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
				continue
			}
			cell := sheet.Cell(srcR, srcC)
			st := sheet.effectiveCellStyle(srcR, srcC)
			sCell := SlideTableCell{
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			}
			if m.isHead {
				sCell.RowSpan = max(m.rowSpan, 1)
				sCell.ColSpan = max(m.colSpan, 1)
			}
			cellW := 0.0
			for dc := 0; dc < sCell.ColSpan && c+dc < nCols; dc++ {
				cellW += colWidths[c+dc]
			}
			cellH := 0.0
			for dr := 0; dr < sCell.RowSpan && r+dr < nRows; dr++ {
				cellH += rowHeights[r+dr]
			}
			if st != nil && !opt.ExcludeStyles {
				sCell.TextVerticalAlign = interopExcelVAlignToSlide(st.VerticalAlign)
				if fp, ok := xlsxMakeCellFillPaint(gfxgo.RectXYWH(0, 0, cellW, cellH), st.GradientFill, st.FillPattern, st.FillColor, st.FillBackgroundColor, false); ok {
					sCell.FillPaint = &fp
					if st.FillColor != nil {
						fc := *st.FillColor
						sCell.Fill = &fc
					} else if st.GradientFill != nil && len(st.GradientFill.Stops) > 0 {
						fc := st.GradientFill.Stops[0].Color
						sCell.Fill = &fc
					}
				}
			}
			if !opt.ExcludeBorders {
				pickVisibleBorder := func(stCand *CellStyle, side int) *CellBorder {
					if stCand == nil || side < 0 || side >= 4 {
						return nil
					}
					cb := stCand.Borders[side]
					if cb == nil {
						return nil
					}
					sty := strings.ToLower(strings.TrimSpace(cb.Style))
					if sty == "" || sty == "none" {
						return nil
					}
					return cb
				}
				toStroke := func(cb *CellBorder) *SceneStroke {
					if cb == nil {
						return nil
					}
					sty := strings.ToLower(strings.TrimSpace(cb.Style))
					if sty == "" || sty == "none" {
						return nil
					}
					col := gfxgo.Black
					if cb.Color != nil {
						col = *cb.Color
					}
					bw, dash, _ := xlsxBorderStrokeSpec(sty, 1.0)
					return &SceneStroke{Paint: SolidScenePaint(col), Width: bw, Dash: dash}
				}
				lastSpanR := min(r+sCell.RowSpan-1, nRows-1)
				lastSpanC := min(c+sCell.ColSpan-1, nCols-1)
				topCB := pickVisibleBorder(st, 0)
				if topCB == nil && lastSpanC > c {
					for dc := c + 1; dc <= lastSpanC; dc++ {
						if cb := pickVisibleBorder(sheet.effectiveCellStyle(srcR, c0+dc), 0); cb != nil {
							topCB = cb
							break
						}
					}
				}
				sCell.Borders[0] = toStroke(topCB)
				var rightCB *CellBorder
				if lastSpanC > c {
					for dr := r; dr <= lastSpanR; dr++ {
						if cb := pickVisibleBorder(sheet.effectiveCellStyle(r0+dr, c0+lastSpanC), 1); cb != nil {
							rightCB = cb
							break
						}
					}
					if rightCB == nil {
						rightCB = pickVisibleBorder(st, 1)
					}
				} else {
					rightCB = pickVisibleBorder(st, 1)
					if rightCB == nil && lastSpanR > r {
						for dr := r + 1; dr <= lastSpanR; dr++ {
							if cb := pickVisibleBorder(sheet.effectiveCellStyle(r0+dr, srcC), 1); cb != nil {
								rightCB = cb
								break
							}
						}
					}
				}
				sCell.Borders[1] = toStroke(rightCB)
				var bottomCB *CellBorder
				if lastSpanR > r {
					for dc := c; dc <= lastSpanC; dc++ {
						if cb := pickVisibleBorder(sheet.effectiveCellStyle(r0+lastSpanR, c0+dc), 2); cb != nil {
							bottomCB = cb
							break
						}
					}
					if bottomCB == nil {
						bottomCB = pickVisibleBorder(st, 2)
					}
				} else {
					bottomCB = pickVisibleBorder(st, 2)
					if bottomCB == nil && lastSpanC > c {
						for dc := c + 1; dc <= lastSpanC; dc++ {
							if cb := pickVisibleBorder(sheet.effectiveCellStyle(srcR, c0+dc), 2); cb != nil {
								bottomCB = cb
								break
							}
						}
					}
				}
				sCell.Borders[2] = toStroke(bottomCB)
				leftCB := pickVisibleBorder(st, 3)
				if leftCB == nil && lastSpanR > r {
					for dr := r + 1; dr <= lastSpanR; dr++ {
						if cb := pickVisibleBorder(sheet.effectiveCellStyle(r0+dr, srcC), 3); cb != nil {
							leftCB = cb
							break
						}
					}
				}
				sCell.Borders[3] = toStroke(leftCB)
				if st != nil {
					if stroke := toStroke(st.Diagonal); stroke != nil {
						if st.DiagonalDown {
							sCell.DiagTLBR = cloneSceneStrokePtr(stroke)
						}
						if st.DiagonalUp {
							sCell.DiagBLTR = cloneSceneStrokePtr(stroke)
						}
					}
				}
			}
			sCell.Paragraphs, sCell.Text = interopBuildSlideCellParagraphs(sheet, cell, st, opt)
			rows[r][c] = sCell
		}
	}
	return &SlideTable{
		ColWidths:  colWidths,
		RowHeights: rowHeights,
		Rows:       rows,
	}, nil
}

// CopyWordTableToSheet 将WordTable写入目标Excel工作表指定起点区域
// 入参: dst 目标Excel工作表指针, src 源Word表格指针, startRow 目标起始0基行号, startCol 目标起始0基列号, opts 可选互转配置
// 返回: error 参数或坐标越界错误
func CopyWordTableToSheet(dst *Sheet, src *WordTable, startRow, startCol int, opts ...InteropOptions) error {
	if dst == nil || src == nil {
		return ErrNilArgument
	}
	if startRow < 0 || startCol < 0 {
		return fmt.Errorf("%w: negative destination coordinate (%d,%d)", ErrOutOfRange, startRow, startCol)
	}
	if len(src.Rows) == 0 {
		return nil
	}
	if err := interopValidateWordTableBounds(src); err != nil {
		return err
	}
	opt := interopResolveOptions(opts)
	nRows, nCols, placements, merges := interopResolveWordTableGrid(src)
	if err := interopValidateSheetDestBounds(startRow, startCol, nRows, nCols, len(src.ColWidths), len(src.Rows)); err != nil {
		return err
	}
	for _, pl := range placements {
		if pl.row < 0 || pl.col < 0 || pl.row > math.MaxInt-startRow || pl.col > math.MaxInt-startCol {
			return fmt.Errorf("%w: destination cell coordinate overflow (%d,%d)+(%d,%d)", ErrOutOfRange, startRow, startCol, pl.row, pl.col)
		}
	}
	if !opt.ExcludeMerges {
		for _, mr := range merges {
			if mr.StartRow < 0 || mr.StartCol < 0 || mr.EndRow < mr.StartRow || mr.EndCol < mr.StartCol || mr.EndRow > math.MaxInt-startRow || mr.EndCol > math.MaxInt-startCol {
				return fmt.Errorf("%w: destination merge range overflow", ErrOutOfRange)
			}
		}
	}
	for c, w := range src.ColWidths {
		if w > 0 {
			_ = dst.SetColWidthPt(startCol+c, w)
		}
	}
	for rIdx, wRow := range src.Rows {
		if wRow.Height > 0 {
			_ = dst.SetRowHeight(startRow+rIdx, wRow.Height)
		}
	}
	for _, pl := range placements {
		if pl.cell == nil || !pl.hasContent {
			continue
		}
		cell := interopWordCellToSheetCell(*pl.cell, opt)
		if opt.CopyFormulas && cell.Formula != "" {
			cell.Formula = interopTranslateWordTableFormula(cell.Formula, startRow, startCol, pl.row, pl.col, nRows, nCols)
			cell.DynamicArray = xlsxFormulaHasDynamicArrayFunc(cell.Formula)
		}
		dst.SetCell(startRow+pl.row, startCol+pl.col, cell)
	}
	if !opt.ExcludeMerges {
		for _, mr := range merges {
			if mr.StartRow < mr.EndRow || mr.StartCol < mr.EndCol {
				_ = dst.MergeCells(startRow+mr.StartRow, startCol+mr.StartCol, startRow+mr.EndRow, startCol+mr.EndCol)
			}
		}
	}
	return nil
}

// CopySlideTableToSheet 将SlideTable写入目标Excel工作表指定起点区域
// 入参: dst 目标Excel工作表指针, src 源幻灯片表格指针, startRow 目标起始0基行号, startCol 目标起始0基列号, opts 可选互转配置
// 返回: error 参数或坐标越界错误
func CopySlideTableToSheet(dst *Sheet, src *SlideTable, startRow, startCol int, opts ...InteropOptions) error {
	if dst == nil || src == nil {
		return ErrNilArgument
	}
	if startRow < 0 || startCol < 0 {
		return fmt.Errorf("%w: negative destination coordinate (%d,%d)", ErrOutOfRange, startRow, startCol)
	}
	if len(src.Rows) == 0 {
		return nil
	}
	opt := interopResolveOptions(opts)
	nRows := len(src.Rows)
	nCols := len(src.ColWidths)
	for _, row := range src.Rows {
		if len(row) > nCols {
			nCols = len(row)
		}
	}
	if err := interopValidateSheetDestBounds(startRow, startCol, nRows, nCols, len(src.ColWidths), len(src.RowHeights)); err != nil {
		return err
	}
	for c, w := range src.ColWidths {
		if w > 0 {
			_ = dst.SetColWidthPt(startCol+c, w)
		}
	}
	for r, h := range src.RowHeights {
		if h > 0 {
			_ = dst.SetRowHeight(startRow+r, h)
		}
	}
	if nCols == 0 {
		return nil
	}
	merges := interopBuildSlideMergeGrid(src, nRows, nCols)
	for r := 0; r < nRows; r++ {
		for c := 0; c < len(src.Rows[r]); c++ {
			sCell := src.Rows[r][c]
			var m interopMergeAnchor
			if merges != nil {
				m = merges[interopCellKey{row: r, col: c}]
			}
			if sCell.Merged || m.isBody {
				continue
			}
			if !opt.ExcludeMerges && m.isHead && (m.rowSpan > 1 || m.colSpan > 1) {
				if m.rowSpan-1 > math.MaxInt-(startRow+r) || m.colSpan-1 > math.MaxInt-(startCol+c) {
					return fmt.Errorf("%w: destination merge span overflow", ErrOutOfRange)
				}
			}
			dst.SetCell(startRow+r, startCol+c, interopSlideCellToSheetCell(sCell, opt))
			if !opt.ExcludeMerges && m.isHead && (m.rowSpan > 1 || m.colSpan > 1) {
				_ = dst.MergeCells(startRow+r, startCol+c, startRow+r+m.rowSpan-1, startCol+c+m.colSpan-1)
			}
		}
	}
	return nil
}

// CopyWordTableToSlideTable 将WordTable转换为原生SlideTable
// 入参: src 源Word表格指针, opts 可选互转配置
// 返回: *SlideTable 转换后的幻灯片表格指针, error 参数错误
func CopyWordTableToSlideTable(src *WordTable, opts ...InteropOptions) (*SlideTable, error) {
	if src == nil {
		return nil, ErrNilArgument
	}
	opt := interopResolveOptions(opts)
	if len(src.Rows) == 0 {
		return &SlideTable{}, nil
	}
	if err := interopValidateWordTableBounds(src); err != nil {
		return nil, err
	}
	nRows, nCols, placements, _ := interopResolveWordTableGrid(src)
	if nCols == 0 {
		return &SlideTable{}, nil
	}
	hi, totalCells := bits.Mul64(uint64(nRows), uint64(nCols))
	maxCells, hasCellLimit := interopResolveMaxCells(opt)
	if hi != 0 || (hasCellLimit && totalCells > maxCells) {
		return nil, fmt.Errorf("%w: word table dimensions (%d,%d) exceed dense table limit", ErrLimitExceeded, nRows, nCols)
	}
	colWidths := make([]float64, nCols)
	for c := 0; c < nCols; c++ {
		if c < len(src.ColWidths) && src.ColWidths[c] > 0 {
			colWidths[c] = src.ColWidths[c]
		}
	}
	for _, pl := range placements {
		if pl.cell != nil && pl.colSpan == 1 && pl.col >= 0 && pl.col < nCols && colWidths[pl.col] <= 0 && pl.cell.Width > 0 {
			colWidths[pl.col] = pl.cell.Width
		}
	}
	for c := 0; c < nCols; c++ {
		if colWidths[c] <= 0 {
			colWidths[c] = interopDefaultColWidthPt
		}
	}
	rowHeights := make([]float64, nRows)
	for r := 0; r < nRows; r++ {
		if src.Rows[r].Height > 0 {
			rowHeights[r] = src.Rows[r].Height
		} else {
			rowHeights[r] = interopDefaultRowHeightPt
		}
	}
	headSlots := make(map[interopCellKey]interopWordGridSlot, len(placements))
	var bodySlots map[interopCellKey]bool
	for _, pl := range placements {
		if pl.row < 0 || pl.row >= nRows || pl.col < 0 || pl.col >= nCols {
			continue
		}
		rs := max(pl.rowSpan, 1)
		cs := max(pl.colSpan, 1)
		if rs > nRows-pl.row {
			rs = nRows - pl.row
		}
		if cs > nCols-pl.col {
			cs = nCols - pl.col
		}
		headSlots[interopCellKey{row: pl.row, col: pl.col}] = interopWordGridSlot{
			cell:    pl.cell,
			isHead:  true,
			rowSpan: rs,
			colSpan: cs,
			headRow: pl.row,
			headCol: pl.col,
		}
		if !opt.ExcludeMerges && (rs > 1 || cs > 1) {
			if bodySlots == nil {
				bodySlots = make(map[interopCellKey]bool)
			}
			for dr := 0; dr < rs; dr++ {
				for dc := 0; dc < cs; dc++ {
					if dr == 0 && dc == 0 {
						continue
					}
					bodySlots[interopCellKey{row: pl.row + dr, col: pl.col + dc}] = true
				}
			}
		}
	}
	rows := make([][]SlideTableCell, nRows)
	for r := 0; r < nRows; r++ {
		rows[r] = make([]SlideTableCell, nCols)
		for c := 0; c < nCols; c++ {
			key := interopCellKey{row: r, col: c}
			if bodySlots != nil && bodySlots[key] {
				rows[r][c] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
				continue
			}
			if sl, ok := headSlots[key]; ok && sl.isHead && sl.cell != nil {
				sCell := interopWordCellToSlideCell(*sl.cell, opt)
				if !opt.ExcludeMerges {
					sCell.RowSpan = max(sl.rowSpan, 1)
					sCell.ColSpan = max(sl.colSpan, 1)
				}
				rows[r][c] = sCell
				continue
			}
			rows[r][c] = SlideTableCell{
				RowSpan:           1,
				ColSpan:           1,
				TextVerticalAlign: "middle",
				Padding:           [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			}
		}
	}
	out := &SlideTable{
		ColWidths:  colWidths,
		RowHeights: rowHeights,
		Rows:       rows,
		RTL:        src.RTL,
	}
	if !opt.ExcludeStyles && src.Look != nil {
		out.FirstRow = src.Look.FirstRow
		out.LastRow = src.Look.LastRow
		out.FirstCol = src.Look.FirstCol
		out.LastCol = src.Look.LastCol
		out.BandRow = !src.Look.NoHBand
		out.BandCol = !src.Look.NoVBand
	}
	return out, nil
}

// CopySlideTableToWordTable 将SlideTable转换为原生WordTable
// 入参: src 源幻灯片表格指针, opts 可选互转配置
// 返回: *WordTable 转换后的Word表格指针, error 参数错误
func CopySlideTableToWordTable(src *SlideTable, opts ...InteropOptions) (*WordTable, error) {
	if src == nil {
		return nil, ErrNilArgument
	}
	opt := interopResolveOptions(opts)
	nRows := len(src.Rows)
	if nRows == 0 {
		return &WordTable{}, nil
	}
	nCols := len(src.ColWidths)
	for _, row := range src.Rows {
		if len(row) > nCols {
			nCols = len(row)
		}
	}
	if nCols == 0 {
		return &WordTable{}, nil
	}
	maxCells, hasCellLimit := interopResolveMaxCells(opt)
	if hi, totalCells := bits.Mul64(uint64(nRows), uint64(nCols)); hi != 0 || (hasCellLimit && totalCells > maxCells) {
		return nil, fmt.Errorf("%w: slide table dimensions (%d,%d) exceed dense table limit", ErrLimitExceeded, nRows, nCols)
	}
	colWidths := make([]float64, nCols)
	totalW := 0.0
	for c := 0; c < nCols; c++ {
		w := interopDefaultColWidthPt
		if c < len(src.ColWidths) && src.ColWidths[c] > 0 {
			w = src.ColWidths[c]
		}
		colWidths[c] = w
		totalW += w
	}
	var merges map[interopCellKey]interopMergeAnchor
	if !opt.ExcludeMerges {
		merges = interopBuildSlideMergeGrid(src, nRows, nCols)
	}
	rows := make([]WordTableRow, nRows)
	for r := 0; r < nRows; r++ {
		rowH := interopDefaultRowHeightPt
		if r < len(src.RowHeights) && src.RowHeights[r] > 0 {
			rowH = src.RowHeights[r]
		}
		wRow := WordTableRow{
			Height: rowH,
		}
		for c := 0; c < nCols; {
			spanC := 1
			spanR := 1
			vMergeCont := false
			headR := r
			headC := c
			headSpanR := 1
			if merges != nil {
				if m, ok := merges[interopCellKey{row: r, col: c}]; ok {
					if m.isBody && m.headRow == r {
						c++
						continue
					}
					if m.isHead {
						spanC = max(m.colSpan, 1)
						spanR = max(m.rowSpan, 1)
						headSpanR = spanR
					} else if m.isBody && m.headCol == c {
						if hm, hok := merges[interopCellKey{row: m.headRow, col: m.headCol}]; hok && hm.isHead {
							spanC = max(hm.colSpan, 1)
							headR = m.headRow
							headC = m.headCol
							headSpanR = max(hm.rowSpan, 1)
							vMergeCont = true
						} else {
							c++
							continue
						}
					} else if m.isBody {
						c++
						continue
					}
				}
			}
			cellW := 0.0
			for dc := 0; dc < spanC && c+dc < nCols; dc++ {
				cellW += colWidths[c+dc]
			}
			var sCell SlideTableCell
			if c < len(src.Rows[r]) {
				sCell = src.Rows[r][c]
			}
			var headCell *SlideTableCell
			if vMergeCont && headR >= 0 && headR < len(src.Rows) && headC >= 0 && headC < len(src.Rows[headR]) {
				hc := src.Rows[headR][headC]
				headCell = &hc
			}
			pad := [4]float64{2.5, 4.0, 2.5, 4.0}
			hasPad := [4]bool{true, true, true, true}
			for pi := 0; pi < 4; pi++ {
				if sCell.Padding[pi] > 0 {
					pad[pi] = sCell.Padding[pi]
				} else if headCell != nil && headCell.Padding[pi] > 0 {
					pad[pi] = headCell.Padding[pi]
				}
			}
			wCell := WordTableCell{
				Width:          cellW,
				WidthType:      "dxa",
				ColSpan:        spanC,
				RowSpan:        spanR,
				VMergeContinue: vMergeCont,
				Padding:        pad,
				HasPadding:     hasPad,
			}
			if !opt.ExcludeStyles {
				va := sCell.TextVerticalAlign
				if va == "" && headCell != nil {
					va = headCell.TextVerticalAlign
				}
				wCell.VerticalAlign = interopNormalizeVAlignWord(va)
				applySlideFill := func(srcCell SlideTableCell) bool {
					if srcCell.NoFill {
						return false
					}
					if srcCell.FillPaint != nil && srcCell.FillPaint.Kind != ScenePaintNone {
						wCell.ShadingPaint = cloneScenePaintPtr(srcCell.FillPaint)
						if srcCell.Fill != nil {
							fc := *srcCell.Fill
							wCell.Shading = &fc
						} else if srcCell.FillPaint.Kind == ScenePaintSolid {
							fc := srcCell.FillPaint.Color
							wCell.Shading = &fc
						} else if len(srcCell.FillPaint.Stops) > 0 {
							fc := srcCell.FillPaint.Stops[0].Color
							wCell.Shading = &fc
						}
						return true
					}
					if srcCell.Fill != nil {
						fc := *srcCell.Fill
						wCell.Shading = &fc
						sp := SolidScenePaint(fc)
						wCell.ShadingPaint = &sp
						return true
					}
					return false
				}
				if !applySlideFill(sCell) && !sCell.NoFill && headCell != nil {
					applySlideFill(*headCell)
				}
			}
			if !opt.ExcludeBorders {
				isLastMergeRow := !vMergeCont || r == headR+headSpanR-1
				for b := 0; b < 4; b++ {
					st := sCell.Borders[b]
					if st == nil && headCell != nil && (b == 1 || b == 3 || (b == 2 && isLastMergeRow)) {
						st = headCell.Borders[b]
					}
					if st != nil {
						wCell.Borders[b] = cloneSceneStrokePtr(st)
						wCell.ExplicitBorders[b] = true
						wCell.BorderStyles[b] = interopStrokeToWordBorderStyle(st)
					}
				}
				if sCell.DiagTLBR != nil {
					wCell.DiagTLBR = cloneSceneStrokePtr(sCell.DiagTLBR)
					wCell.DiagTLBRStyle = interopStrokeToWordBorderStyle(sCell.DiagTLBR)
				}
				if sCell.DiagBLTR != nil {
					wCell.DiagBLTR = cloneSceneStrokePtr(sCell.DiagBLTR)
					wCell.DiagBLTRStyle = interopStrokeToWordBorderStyle(sCell.DiagBLTR)
				}
			}
			if !vMergeCont && !(opt.ExcludeMerges && sCell.Merged) {
				wCell.Blocks = interopSlideCellToWordBlocks(sCell, opt)
			} else {
				wCell.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{}}}
			}
			wRow.Cells = append(wRow.Cells, wCell)
			c += spanC
		}
		rows[r] = wRow
	}
	out := &WordTable{
		ColWidths:         colWidths,
		Rows:              rows,
		Width:             totalW,
		WidthType:         "dxa",
		LayoutFixed:       true,
		HasLayout:         true,
		RTL:               src.RTL,
		DefaultPadding:    [4]float64{2.5, 4.0, 2.5, 4.0},
		HasDefaultPadding: [4]bool{true, true, true, true},
	}
	if !opt.ExcludeStyles && (src.FirstRow || src.LastRow || src.FirstCol || src.LastCol || src.BandRow || src.BandCol) {
		out.Look = &WordTableLook{
			FirstRow: src.FirstRow,
			LastRow:  src.LastRow,
			FirstCol: src.FirstCol,
			LastCol:  src.LastCol,
			NoHBand:  !src.BandRow,
			NoVBand:  !src.BandCol,
		}
	}
	return out, nil
}

// CopyChartToWord 将Chart深拷贝并清除过期源包快照后插入目标WordDocument，返回包含该图表的WordParagraph指针
// 入参: dst 目标Word文档指针（不可为nil）, src 源图表指针（不可为nil）, opts 可选互转配置
// 返回: *WordParagraph 包含原生WordChart的段落指针, error 参数错误
func CopyChartToWord(dst *WordDocument, src *Chart, opts ...InteropOptions) (*WordParagraph, error) {
	if dst == nil || src == nil {
		return nil, ErrNilArgument
	}
	opt := interopResolveOptions(opts)
	cloned := interopPrepareChart(src, opt)
	return dst.AddChart(cloned, interopDefaultChartWPt, interopDefaultChartHPt), nil
}

// CopyChartToSlide 将Chart深拷贝并清除过期源包快照后添加到目标幻灯片指定位置，返回新增图表SlideElement指针
// 入参: dst 目标幻灯片指针（不可为nil）, src 源图表指针（不可为nil）, bounds 图表包围盒（为空时采用默认尺寸）, opts 可选互转配置
// 返回: *SlideElement 新增的Kind为"chart"幻灯片元素指针, error 参数错误
func CopyChartToSlide(dst *Slide, src *Chart, bounds gfxgo.Rect, opts ...InteropOptions) (*SlideElement, error) {
	if dst == nil || src == nil {
		return nil, ErrNilArgument
	}
	if bounds.Empty() {
		bounds = gfxgo.RectXYWH(interopDefaultSlideChartX, interopDefaultSlideChartY, interopDefaultSlideChartW, interopDefaultSlideChartH)
	}
	opt := interopResolveOptions(opts)
	cloned := interopPrepareChart(src, opt)
	return dst.AddChart(bounds, cloned), nil
}

// CopyChartToSheet 将Chart深拷贝并清除过期源包快照后锚定写入目标Excel工作表指定单元格矩形区域
// 入参: dst 目标工作表指针（不可为nil）, src 源图表指针（不可为nil）, fromRow 起始0基行号, fromCol 起始0基列号, toRow 结束0基行号, toCol 结束0基列号, opts 可选互转配置
// 返回: error 参数或坐标越界错误
func CopyChartToSheet(dst *Sheet, src *Chart, fromRow, fromCol, toRow, toCol int, opts ...InteropOptions) error {
	if dst == nil || src == nil {
		return ErrNilArgument
	}
	r0, c0, r1, c1, ok := interopNormalizeRange(fromRow, fromCol, toRow, toCol)
	if !ok {
		return fmt.Errorf("%w: negative chart anchor coordinate (%d,%d)-(%d,%d)", ErrOutOfRange, fromRow, fromCol, toRow, toCol)
	}
	opt := interopResolveOptions(opts)
	cloned := interopPrepareChart(src, opt)
	name := strings.TrimSpace(cloned.Title)
	if name == "" {
		name = "Chart"
	}
	dst.AddChart(SheetChart{
		Name:    name,
		FromRow: r0,
		FromCol: c0,
		ToRow:   r1,
		ToCol:   c1,
		Chart:   cloned,
	})
	return nil
}

// interopValidateWordTableBounds 校验WordTable各行GridBefore与单元格跨度不会引发整数溢出
// 入参: src 源Word表格指针
// 返回: error 存在非法负值或列跨度溢出错误
func interopValidateWordTableBounds(src *WordTable) error {
	if src == nil {
		return nil
	}
	for rIdx := range src.Rows {
		wRow := &src.Rows[rIdx]
		if wRow.GridBefore < 0 {
			return fmt.Errorf("%w: negative word table GridBefore %d at row %d", ErrOutOfRange, wRow.GridBefore, rIdx)
		}
		colSum := wRow.GridBefore
		for cIdx := range wRow.Cells {
			cs := max(wRow.Cells[cIdx].ColSpan, 1)
			if cs > math.MaxInt-colSum {
				return fmt.Errorf("%w: word table column span overflow at row %d", ErrOutOfRange, rIdx)
			}
			colSum += cs
		}
	}
	return nil
}

// interopValidateSheetDestBounds 校验写入目标工作表起始坐标与行列跨度不会引发整数溢出
// 入参: startRow 起始0基行号, startCol 起始0基列号, nRows 目标行数, nCols 目标列数, colWidthsLen 列宽切片长度, rowHeightsLen 行高切片长度
// 返回: error 目标坐标越界或整数溢出错误
func interopValidateSheetDestBounds(startRow, startCol, nRows, nCols, colWidthsLen, rowHeightsLen int) error {
	if startRow < 0 || startCol < 0 {
		return fmt.Errorf("%w: negative destination coordinate (%d,%d)", ErrOutOfRange, startRow, startCol)
	}
	maxRowDelta := max(nRows, rowHeightsLen)
	if maxRowDelta > 0 && maxRowDelta-1 > math.MaxInt-startRow {
		return fmt.Errorf("%w: destination row coordinate overflow (%d+%d)", ErrOutOfRange, startRow, maxRowDelta)
	}
	maxColDelta := max(nCols, colWidthsLen)
	if maxColDelta > 0 && maxColDelta-1 > math.MaxInt-startCol {
		return fmt.Errorf("%w: destination column coordinate overflow (%d+%d)", ErrOutOfRange, startCol, maxColDelta)
	}
	return nil
}

// interopResolveOptions 合并可变InteropOptions参数切片，零参时返回默认全保留配置
// 入参: opts 可选互转配置切片
// 返回: InteropOptions 合并后的配置
func interopResolveOptions(opts []InteropOptions) InteropOptions {
	var out InteropOptions
	for _, o := range opts {
		out.ExcludeStyles = out.ExcludeStyles || o.ExcludeStyles
		out.ExcludeBorders = out.ExcludeBorders || o.ExcludeBorders
		out.ExcludeMerges = out.ExcludeMerges || o.ExcludeMerges
		out.CopyFormulas = out.CopyFormulas || o.CopyFormulas
		if o.MaxCells != 0 {
			out.MaxCells = o.MaxCells
		}
	}
	return out
}

// interopPrepareChart 深拷贝Chart并按InteropOptions清理过期包快照、透视图源、样式、边框与公式引用
// 入参: src 源图表指针, opt 互转配置
// 返回: *Chart 清理后的独立Chart副本
func interopPrepareChart(src *Chart, opt InteropOptions) *Chart {
	cloned := cloneChartPtr(src)
	cloned.RawXML = nil
	cloned.ExternalWorkbook = nil
	cloned.PivotSource = nil
	if opt.ExcludeStyles {
		cloned.StyleID = 0
		cloned.StyleXML = nil
		cloned.ColorStyleXML = nil
		cloned.Background = nil
		cloned.PlotBackground = nil
		cloned.TitleStyle = nil
		cloned.Legend.Fill = nil
		cloned.Legend.TextStyle = nil
		for i := range cloned.Series {
			cloned.Series[i].Fill = nil
			cloned.Series[i].InvertFill = nil
			cloned.Series[i].MarkerFill = nil
		}
	}
	if opt.ExcludeBorders {
		cloned.Border = nil
		cloned.PlotBorder = nil
		cloned.Legend.Stroke = nil
		cloned.CategoryAxis.Stroke = nil
		cloned.ValueAxis.Stroke = nil
		if cloned.SecondaryCategoryAxis != nil {
			cloned.SecondaryCategoryAxis.Stroke = nil
		}
		if cloned.SecondaryValueAxis != nil {
			cloned.SecondaryValueAxis.Stroke = nil
		}
		if cloned.DepthAxis != nil {
			cloned.DepthAxis.Stroke = nil
		}
		for i := range cloned.Series {
			cloned.Series[i].Stroke = nil
			cloned.Series[i].MarkerStroke = nil
		}
	}
	if !opt.CopyFormulas {
		if cloned.Title != "" {
			cloned.TitleFormula = ""
		}
		if cloned.CategoryAxis.Title != "" {
			cloned.CategoryAxis.TitleFormula = ""
		}
		if cloned.ValueAxis.Title != "" {
			cloned.ValueAxis.TitleFormula = ""
		}
		if cloned.SecondaryCategoryAxis != nil && cloned.SecondaryCategoryAxis.Title != "" {
			cloned.SecondaryCategoryAxis.TitleFormula = ""
		}
		if cloned.SecondaryValueAxis != nil && cloned.SecondaryValueAxis.Title != "" {
			cloned.SecondaryValueAxis.TitleFormula = ""
		}
		if cloned.DepthAxis != nil && cloned.DepthAxis.Title != "" {
			cloned.DepthAxis.TitleFormula = ""
		}
		for i := range cloned.Series {
			s := &cloned.Series[i]
			if s.Name != "" {
				s.NameFormula = ""
			}
			if len(s.Categories) > 0 || len(s.CategoryLevels) > 0 {
				s.CategoryFormula = ""
			}
			if len(s.Values) > 0 {
				s.ValueFormula = ""
			}
			if len(s.XValues) > 0 {
				s.XFormula = ""
			}
			if len(s.BubbleSizes) > 0 {
				s.BubbleFormula = ""
			}
			if len(s.CustomDataLabels) > 0 {
				s.DataLabelsRange = ""
			}
		}
	}
	return cloned
}

// interopNormalizeRange 规范化选区起止行列并校验非负合法性
// 入参: r0 起始行, c0 起始列, r1 结束行, c1 结束列
// 返回: int 最小行, int 最小列, int 最大行, int 最大列, bool 是否合法
func interopNormalizeRange(r0, c0, r1, c1 int) (int, int, int, int, bool) {
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	if r0 < 0 || c0 < 0 {
		return 0, 0, 0, 0, false
	}
	return r0, c0, r1, c1, true
}

// interopSheetContentBounds 计算工作表实际存在单元格数据或合并区域的真实行列上界
// 入参: sheet 源工作表指针
// 返回: int 最大有内容行号, int 最大有内容列号, bool 是否存在任意内容或合并区域
func interopSheetContentBounds(sheet *Sheet) (int, int, bool) {
	if sheet == nil {
		return 0, 0, false
	}
	maxR, maxC := -1, -1
	for r, cols := range sheet.Rows {
		if r < 0 || len(cols) == 0 {
			continue
		}
		for c, cell := range cols {
			if c < 0 {
				continue
			}
			if cell.Type == CellEmpty && cell.Text == "" && cell.Raw == "" && cell.Formula == "" && len(cell.RichText) == 0 && cell.Style == nil && cell.LinkURI == "" {
				continue
			}
			if r > maxR {
				maxR = r
			}
			if c > maxC {
				maxC = c
			}
		}
	}
	for _, m := range sheet.Merges {
		mr1 := max(m.StartRow, m.EndRow)
		mc1 := max(m.StartCol, m.EndCol)
		if mr1 >= 0 && mc1 >= 0 {
			if mr1 > maxR {
				maxR = mr1
			}
			if mc1 > maxC {
				maxC = mc1
			}
		}
	}
	if maxR < 0 || maxC < 0 {
		return 0, 0, false
	}
	return maxR, maxC, true
}

// interopSheetContentBoundsInRange 计算工作表在指定选区交集内的真实有效单元格或合并区域行列上界
// 入参: sheet 源工作表指针, r0 选区首行, c0 选区首列, r1 选区末行, c1 选区末列
// 返回: int 选区内最大有内容行号, int 选区内最大有内容列号, bool 选区内是否存在任意内容或合并区域
func interopSheetContentBoundsInRange(sheet *Sheet, r0, c0, r1, c1 int) (int, int, bool) {
	if sheet == nil {
		return 0, 0, false
	}
	maxR, maxC := -1, -1
	for r, cols := range sheet.Rows {
		if r < r0 || r > r1 || len(cols) == 0 {
			continue
		}
		for c, cell := range cols {
			if c < c0 || c > c1 {
				continue
			}
			if cell.Type == CellEmpty && cell.Text == "" && cell.Raw == "" && cell.Formula == "" && len(cell.RichText) == 0 && cell.Style == nil && cell.LinkURI == "" {
				continue
			}
			if r > maxR {
				maxR = r
			}
			if c > maxC {
				maxC = c
			}
		}
	}
	for _, m := range sheet.Merges {
		sr, er := min(m.StartRow, m.EndRow), max(m.StartRow, m.EndRow)
		sc, ec := min(m.StartCol, m.EndCol), max(m.StartCol, m.EndCol)
		mr0, mc0 := max(sr, r0), max(sc, c0)
		mr1, mc1 := min(er, r1), min(ec, c1)
		if mr0 <= mr1 && mc0 <= mc1 {
			if mr1 > maxR {
				maxR = mr1
			}
			if mc1 > maxC {
				maxC = mc1
			}
		}
	}
	if maxR < r0 || maxC < c0 {
		return 0, 0, false
	}
	return maxR, maxC, true
}

// interopResolveMaxCells 按零值取防OOM默认值、负值不限的规则解析跨格式表格互转的单元格数上限
// 入参: opt 互转配置项
// 返回: uint64 生效单元格数上限, bool 是否启用上限检查
func interopResolveMaxCells(opt InteropOptions) (uint64, bool) {
	if opt.MaxCells < 0 {
		return 0, false
	}
	if opt.MaxCells > 0 {
		return uint64(opt.MaxCells), true
	}
	return interopMaxTableCells, true
}

// interopClampRangeToSheet 规范化选区并对超出工作表真实数据或合并边界的超大选区执行溢出安全裁剪与防OOM保护
// 入参: sheet 源工作表指针, rng 目标选区范围, opt 互转配置项
// 返回: int 裁剪后起始行, int 裁剪后起始列, int 裁剪后结束行, int 裁剪后结束列, error 选区非法或超出上限错误
func interopClampRangeToSheet(sheet *Sheet, rng CellRange, opt InteropOptions) (int, int, int, int, error) {
	r0, c0, r1, c1, ok := interopNormalizeRange(rng.StartRow, rng.StartCol, rng.EndRow, rng.EndCol)
	if !ok {
		return 0, 0, 0, 0, fmt.Errorf("%w: negative cell range (%d,%d)-(%d,%d)", ErrOutOfRange, rng.StartRow, rng.StartCol, rng.EndRow, rng.EndCol)
	}
	maxCells, hasCellLimit := interopResolveMaxCells(opt)
	rowSpan := uint64(r1-r0) + 1
	colSpan := uint64(c1-c0) + 1
	hi, total := bits.Mul64(rowSpan, colSpan)
	if hasCellLimit && (rowSpan > interopClampTriggerRows || colSpan > interopClampTriggerCols || hi != 0 || total > interopClampTriggerCells) {
		maxR, maxC, hasContent := interopSheetContentBounds(sheet)
		if !hasContent {
			return 0, 0, 0, 0, fmt.Errorf("%w: empty sheet for huge range", ErrOutOfRange)
		}
		if r1 > maxR {
			r1 = maxR
		}
		if c1 > maxC {
			c1 = maxC
		}
		if r0 > r1 || c0 > c1 {
			return 0, 0, 0, 0, fmt.Errorf("%w: range outside sheet content bounds", ErrOutOfRange)
		}
		rowSpan = uint64(r1-r0) + 1
		colSpan = uint64(c1-c0) + 1
		hi, total = bits.Mul64(rowSpan, colSpan)
		if hi != 0 || total > maxCells {
			inR, inC, hasIn := interopSheetContentBoundsInRange(sheet, r0, c0, r1, c1)
			if !hasIn {
				return 0, 0, 0, 0, fmt.Errorf("%w: range outside sheet content bounds", ErrOutOfRange)
			}
			r1 = inR
			c1 = inC
			rowSpan = uint64(r1-r0) + 1
			colSpan = uint64(c1-c0) + 1
			hi, total = bits.Mul64(rowSpan, colSpan)
		}
	}
	if rowSpan > uint64(math.MaxInt) || colSpan > uint64(math.MaxInt) || hi != 0 {
		return 0, 0, 0, 0, fmt.Errorf("%w: range (%d,%d)-(%d,%d) overflows table dimensions", ErrOutOfRange, r0, c0, r1, c1)
	}
	if hasCellLimit && total > maxCells {
		return 0, 0, 0, 0, fmt.Errorf("%w: range (%d,%d)-(%d,%d) exceeds dense table limit", ErrLimitExceeded, r0, c0, r1, c1)
	}
	return r0, c0, r1, c1, nil
}

// interopBuildSheetMergeGrid 将工作表合并区域裁剪并构建为稀疏局部合并映射，自动跳过重叠合并区确保所有头格跨度>=1
// 入参: sheet 源工作表指针, r0 选区首行, c0 选区首列, r1 选区末行, c1 选区末列
// 返回: map[interopCellKey]interopMergeAnchor 稀疏局部合并映射（无命中合并区时返回nil）
func interopBuildSheetMergeGrid(sheet *Sheet, r0, c0, r1, c1 int) map[interopCellKey]interopMergeAnchor {
	if sheet == nil || len(sheet.Merges) == 0 {
		return nil
	}
	var accepted []CellRange
	var grid map[interopCellKey]interopMergeAnchor
	for _, m := range sheet.Merges {
		sr, sc := m.StartRow, m.StartCol
		er, ec := m.EndRow, m.EndCol
		if sr > er {
			sr, er = er, sr
		}
		if sc > ec {
			sc, ec = ec, sc
		}
		mr0 := max(sr, r0)
		mc0 := max(sc, c0)
		mr1 := min(er, r1)
		mc1 := min(ec, c1)
		if mr0 > mr1 || mc0 > mc1 {
			continue
		}
		lr0, lc0 := mr0-r0, mc0-c0
		lr1, lc1 := mr1-r0, mc1-c0
		overlap := false
		for _, ex := range accepted {
			if lr0 <= ex.EndRow && lr1 >= ex.StartRow && lc0 <= ex.EndCol && lc1 >= ex.StartCol {
				overlap = true
				break
			}
		}
		if overlap {
			continue
		}
		accepted = append(accepted, CellRange{StartRow: lr0, StartCol: lc0, EndRow: lr1, EndCol: lc1})
		if grid == nil {
			grid = make(map[interopCellKey]interopMergeAnchor)
		}
		grid[interopCellKey{row: lr0, col: lc0}] = interopMergeAnchor{
			rowSpan: lr1 - lr0 + 1,
			colSpan: lc1 - lc0 + 1,
			isHead:  true,
			headRow: lr0,
			headCol: lc0,
		}
		for r := lr0; r <= lr1; r++ {
			for c := lc0; c <= lc1; c++ {
				if r == lr0 && c == lc0 {
					continue
				}
				grid[interopCellKey{row: r, col: c}] = interopMergeAnchor{
					isBody:  true,
					headRow: lr0,
					headCol: lc0,
				}
			}
		}
	}
	return grid
}

// interopBuildSlideMergeGrid 将SlideTable的合并跨度构建为无重叠的稀疏局部合并映射，确保所有头格跨度>=1且不越界
// 入参: src 源幻灯片表格指针, nRows 表格总行数, nCols 表格总列数
// 返回: map[interopCellKey]interopMergeAnchor 稀疏局部合并映射（无合并区时返回nil）
func interopBuildSlideMergeGrid(src *SlideTable, nRows, nCols int) map[interopCellKey]interopMergeAnchor {
	var accepted []CellRange
	var grid map[interopCellKey]interopMergeAnchor
	for r := 0; r < nRows && r < len(src.Rows); r++ {
		for c := 0; c < nCols && c < len(src.Rows[r]); c++ {
			sCell := src.Rows[r][c]
			if sCell.Merged {
				continue
			}
			rs := max(sCell.RowSpan, 1)
			cs := max(sCell.ColSpan, 1)
			if rs > nRows-r {
				rs = nRows - r
			}
			if cs > nCols-c {
				cs = nCols - c
			}
			if rs == 1 && cs == 1 {
				continue
			}
			lr1, lc1 := r+rs-1, c+cs-1
			overlap := false
			for _, ex := range accepted {
				if r <= ex.EndRow && lr1 >= ex.StartRow && c <= ex.EndCol && lc1 >= ex.StartCol {
					overlap = true
					break
				}
			}
			if overlap {
				continue
			}
			accepted = append(accepted, CellRange{StartRow: r, StartCol: c, EndRow: lr1, EndCol: lc1})
			if grid == nil {
				grid = make(map[interopCellKey]interopMergeAnchor)
			}
			grid[interopCellKey{row: r, col: c}] = interopMergeAnchor{
				rowSpan: rs,
				colSpan: cs,
				isHead:  true,
				headRow: r,
				headCol: c,
			}
			for dr := 0; dr < rs; dr++ {
				for dc := 0; dc < cs; dc++ {
					if dr == 0 && dc == 0 {
						continue
					}
					grid[interopCellKey{row: r + dr, col: c + dc}] = interopMergeAnchor{
						isBody:  true,
						headRow: r,
						headCol: c,
					}
				}
			}
		}
	}
	return grid
}

// interopResolveWordTableGrid 解析WordTable的GridBefore、RowSpan与VMergeContinue为规范二维放置列表与合并区间切片
// 入参: src 源Word表格指针
// 返回: int 总行数, int 总列数, []interopWordGridPlacement 放置列表, []CellRange 局部0基合并区间切片
func interopResolveWordTableGrid(src *WordTable) (int, int, []interopWordGridPlacement, []CellRange) {
	nRows := len(src.Rows)
	if nRows == 0 {
		return 0, 0, nil, nil
	}
	type vMergeTrack struct {
		startRow int
		colSpan  int
		placeIdx int
	}
	safeAdd := func(a, b int) int {
		if b <= 0 {
			return a
		}
		if a > math.MaxInt-b {
			return math.MaxInt
		}
		return a + b
	}
	activeVMerge := make(map[int]*vMergeTrack)
	occRanges := make([][]interopColSpan, nRows)
	rsSpanStart := make(map[int]map[int]int)
	markOccSpan := func(r, start, length int) {
		if r < 0 || r >= nRows || length <= 0 {
			return
		}
		occRanges[r] = append(occRanges[r], interopColSpan{start: start, end: safeAdd(start, length)})
	}
	occEndAt := func(r, col int) (int, bool) {
		end := col
		found := false
		for _, sp := range occRanges[r] {
			if sp.start <= col && col < sp.end {
				if !found || sp.end > end {
					end = sp.end
					found = true
				}
			}
		}
		return end, found
	}
	skipAllOcc := func(r, col int) int {
		for {
			nextC, yes := occEndAt(r, col)
			if !yes || nextC <= col {
				return col
			}
			col = nextC
		}
	}
	skipNonRSOcc := func(r, col int) int {
		rsRow := rsSpanStart[r]
		for {
			if rsRow != nil && rsRow[col] > 0 {
				return col
			}
			nextC, yes := occEndAt(r, col)
			if !yes || nextC <= col {
				return col
			}
			limit := nextC
			for k, v := range rsRow {
				if v > 0 && k > col && k < limit {
					limit = k
				}
			}
			col = limit
		}
	}
	availSpan := func(r, col, want int) int {
		if want <= 0 {
			return 0
		}
		limit := safeAdd(col, want)
		for _, sp := range occRanges[r] {
			if sp.start <= col && col < sp.end {
				return 0
			}
			if sp.start > col && sp.start < limit {
				limit = sp.start
			}
		}
		return limit - col
	}
	tableCols := len(src.ColWidths)
	for _, r := range src.Rows {
		rc := max(r.GridBefore, 0)
		for _, c := range r.Cells {
			rc = safeAdd(rc, max(c.ColSpan, 1))
		}
		if rc > tableCols {
			tableCols = rc
		}
	}
	var placements []interopWordGridPlacement
	var pendingMerges []CellRange
	closeActiveOverlap := func(fromCol, toCol, endRow int) {
		for cKey, tr := range activeVMerge {
			if safeAdd(cKey, tr.colSpan) > fromCol && cKey < toCol {
				spanR := max(endRow-tr.startRow+1, 1)
				if tr.placeIdx >= 0 && tr.placeIdx < len(placements) {
					placements[tr.placeIdx].rowSpan = spanR
				}
				if tr.startRow < endRow || tr.colSpan > 1 {
					pendingMerges = append(pendingMerges, CellRange{
						StartRow: tr.startRow,
						StartCol: cKey,
						EndRow:   endRow,
						EndCol:   safeAdd(cKey, tr.colSpan-1),
					})
				}
				delete(activeVMerge, cKey)
			}
		}
	}
	maxCols := tableCols
	for rIdx := range src.Rows {
		wRow := &src.Rows[rIdx]
		colCur := max(wRow.GridBefore, 0)
		rowSpanOccCols := 0
		for _, sp := range rsSpanStart[rIdx] {
			rowSpanOccCols = safeAdd(rowSpanOccCols, sp)
		}
		rowCellsCols := colCur
		for _, c := range wRow.Cells {
			rowCellsCols = safeAdd(rowCellsCols, max(c.ColSpan, 1))
		}
		rowOmittedRS := rowSpanOccCols > 0 && safeAdd(rowCellsCols, rowSpanOccCols) <= tableCols
		rowSeenCols := make(map[int]bool)
		for cIdx := range wRow.Cells {
			wCell := &wRow.Cells[cIdx]
			cs := max(wCell.ColSpan, 1)
			rs := max(wCell.RowSpan, 1)
			if wCell.VMergeContinue {
				if rowOmittedRS {
					colCur = skipAllOcc(rIdx, colCur)
				} else {
					colCur = skipNonRSOcc(rIdx, colCur)
					if rsSpanStart[rIdx] != nil && rsSpanStart[rIdx][colCur] > 0 {
						delete(rsSpanStart[rIdx], colCur)
						colCur = safeAdd(colCur, cs)
						continue
					}
				}
				if tr, ok := activeVMerge[colCur]; ok && tr.colSpan == cs {
					rowSeenCols[colCur] = true
					markOccSpan(rIdx, colCur, cs)
					if endC := safeAdd(colCur, cs); endC > maxCols {
						maxCols = endC
					}
					colCur = safeAdd(colCur, cs)
					continue
				}
				closeActiveOverlap(colCur, safeAdd(colCur, cs), rIdx-1)
				effCS := availSpan(rIdx, colCur, cs)
				if effCS > 0 {
					markOccSpan(rIdx, colCur, effCS)
					if endC := safeAdd(colCur, effCS); endC > maxCols {
						maxCols = endC
					}
					if effCS > 1 {
						pendingMerges = append(pendingMerges, CellRange{
							StartRow: rIdx,
							StartCol: colCur,
							EndRow:   rIdx,
							EndCol:   safeAdd(colCur, effCS-1),
						})
					}
					hasContent := interopWordBlocksHaveContent(wCell.Blocks)
					if hasContent || effCS > 1 {
						placements = append(placements, interopWordGridPlacement{
							row:        rIdx,
							col:        colCur,
							rowSpan:    1,
							colSpan:    effCS,
							cell:       wCell,
							hasContent: hasContent,
						})
					}
				}
				colCur = safeAdd(colCur, cs)
				continue
			}
			colCur = skipAllOcc(rIdx, colCur)
			effCS := availSpan(rIdx, colCur, cs)
			if effCS == 0 {
				effCS = 1
			}
			closeActiveOverlap(colCur, safeAdd(colCur, effCS), rIdx-1)
			effRS := min(rs, nRows-rIdx)
			if effRS < 1 {
				effRS = 1
			}
			placeIdx := len(placements)
			placements = append(placements, interopWordGridPlacement{
				row:        rIdx,
				col:        colCur,
				rowSpan:    effRS,
				colSpan:    effCS,
				cell:       wCell,
				hasContent: true,
			})
			if effRS > 1 {
				for dr := 0; dr < effRS; dr++ {
					if dr > 0 {
						if rsSpanStart[rIdx+dr] == nil {
							rsSpanStart[rIdx+dr] = make(map[int]int)
						}
						rsSpanStart[rIdx+dr][colCur] = effCS
					}
					markOccSpan(rIdx+dr, colCur, effCS)
				}
				pendingMerges = append(pendingMerges, CellRange{
					StartRow: rIdx,
					StartCol: colCur,
					EndRow:   rIdx + effRS - 1,
					EndCol:   safeAdd(colCur, effCS-1),
				})
			} else {
				activeVMerge[colCur] = &vMergeTrack{startRow: rIdx, colSpan: effCS, placeIdx: placeIdx}
				rowSeenCols[colCur] = true
				markOccSpan(rIdx, colCur, effCS)
			}
			if endC := safeAdd(colCur, effCS); endC > maxCols {
				maxCols = endC
			}
			colCur = safeAdd(colCur, cs)
		}
		for cKey, tr := range activeVMerge {
			if !rowSeenCols[cKey] {
				spanR := max(rIdx-tr.startRow, 1)
				if tr.placeIdx >= 0 && tr.placeIdx < len(placements) {
					placements[tr.placeIdx].rowSpan = spanR
				}
				if tr.startRow < rIdx-1 || tr.colSpan > 1 {
					pendingMerges = append(pendingMerges, CellRange{
						StartRow: tr.startRow,
						StartCol: cKey,
						EndRow:   rIdx - 1,
						EndCol:   safeAdd(cKey, tr.colSpan-1),
					})
				}
				delete(activeVMerge, cKey)
			}
		}
	}
	lastRow := nRows - 1
	for cKey, tr := range activeVMerge {
		spanR := max(lastRow-tr.startRow+1, 1)
		if tr.placeIdx >= 0 && tr.placeIdx < len(placements) {
			placements[tr.placeIdx].rowSpan = spanR
		}
		if tr.startRow < lastRow || tr.colSpan > 1 {
			pendingMerges = append(pendingMerges, CellRange{
				StartRow: tr.startRow,
				StartCol: cKey,
				EndRow:   lastRow,
				EndCol:   safeAdd(cKey, tr.colSpan-1),
			})
		}
	}
	return nRows, maxCols, placements, pendingMerges
}

// interopExcelHAlignToAlign 将Excel水平对齐值映射为Word/PPTX通用水平对齐标识
// 入参: ha Excel水平对齐名, cellType 单元格数据类型
// 返回: string 规范化水平对齐名(left/center/right/justify)
func interopExcelHAlignToAlign(ha string, cellType CellValueType) string {
	switch strings.ToLower(strings.TrimSpace(ha)) {
	case "left":
		return "left"
	case "center", "centercontinuous":
		return "center"
	case "right":
		return "right"
	case "justify", "distributed":
		return "justify"
	default:
		if cellType == CellNumber {
			return "right"
		}
		if cellType == CellBool {
			return "center"
		}
		return "left"
	}
}

// interopNormalizeHAlign 将Word/PPTX各类水平对齐别名规范化为left/center/right/justify
// 入参: ha 原始水平对齐名
// 返回: string 规范化水平对齐名，无法识别时返回空串
func interopNormalizeHAlign(ha string) string {
	switch strings.ToLower(strings.TrimSpace(ha)) {
	case "l", "left":
		return "left"
	case "ctr", "center":
		return "center"
	case "r", "right":
		return "right"
	case "just", "justify", "dist", "distributed", "both":
		return "justify"
	default:
		return ""
	}
}

// interopExcelVAlignToWord 将Excel垂直对齐值映射为Word单元格对齐标识
// 入参: va Excel垂直对齐名
// 返回: string Word垂直对齐名(top/center/bottom)
func interopExcelVAlignToWord(va string) string {
	switch strings.ToLower(strings.TrimSpace(va)) {
	case "top":
		return "top"
	case "bottom":
		return "bottom"
	default:
		return "center"
	}
}

// interopExcelVAlignToSlide 将Excel垂直对齐值映射为PPTX表格单元格对齐标识
// 入参: va Excel垂直对齐名
// 返回: string PPTX垂直对齐名(top/middle/bottom)
func interopExcelVAlignToSlide(va string) string {
	switch strings.ToLower(strings.TrimSpace(va)) {
	case "top":
		return "top"
	case "bottom":
		return "bottom"
	default:
		return "middle"
	}
}

// interopNormalizeVAlignWord 将PPTX/通用垂直对齐名映射为Word垂直对齐标识
// 入参: va 原始垂直对齐名
// 返回: string Word垂直对齐名(top/center/bottom)
func interopNormalizeVAlignWord(va string) string {
	switch strings.ToLower(strings.TrimSpace(va)) {
	case "t", "top":
		return "top"
	case "b", "bottom":
		return "bottom"
	default:
		return "center"
	}
}

// interopNormalizeVAlignSlide 将Word/通用垂直对齐名映射为PPTX垂直对齐标识
// 入参: va 原始垂直对齐名
// 返回: string PPTX垂直对齐名(top/middle/bottom)
func interopNormalizeVAlignSlide(va string) string {
	switch strings.ToLower(strings.TrimSpace(va)) {
	case "t", "top":
		return "top"
	case "b", "bottom":
		return "bottom"
	default:
		return "middle"
	}
}

// interopExcelBorderStyleToWord 将Excel边框样式名映射为Word边框样式名
// 入参: sty 小写Excel边框样式名
// 返回: string Word/DrawingML边框样式名
func interopExcelBorderStyleToWord(sty string) string {
	switch sty {
	case "double":
		return "double"
	case "dashed", "mediumdashed":
		return "dashed"
	case "dotted":
		return "dotted"
	case "dashdot", "mediumdashdot", "slantdashdot":
		return "dotDash"
	case "dashdotdot", "mediumdashdotdot":
		return "dotDotDash"
	default:
		return "single"
	}
}

// interopStrokeToWordBorderStyle 根据SceneStroke虚线样式推导Word边框样式名
// 入参: st 源描边指针
// 返回: string Word边框样式名
func interopStrokeToWordBorderStyle(st *SceneStroke) string {
	if st == nil {
		return ""
	}
	if len(st.Dash) >= 6 {
		return "dotDotDash"
	}
	if len(st.Dash) == 4 {
		return "dotDash"
	}
	if len(st.Dash) == 2 {
		if st.Dash[0] <= st.Width*1.5 {
			return "dotted"
		}
		return "dashed"
	}
	return "single"
}

// interopStrokeToCellBorder 将Word/PPTX SceneStroke转换为Excel CellBorder定义
// 入参: st 源描边指针, wStyle 可选Word边框样式名
// 返回: *CellBorder 转换后的Excel边框指针
func interopStrokeToCellBorder(st *SceneStroke, wStyle string) *CellBorder {
	if st == nil || st.Paint.Kind == ScenePaintNone || st.Width <= 0 {
		return nil
	}
	col := st.Paint.Color
	style := "thin"
	lowW := strings.ToLower(strings.TrimSpace(wStyle))
	switch {
	case lowW == "double":
		style = "double"
	case lowW == "dotted":
		style = "dotted"
	case lowW == "dashed" || len(st.Dash) == 2:
		if st.Width >= 1.4 {
			style = "mediumDashed"
		} else {
			style = "dashed"
		}
	case lowW == "dotdash" || len(st.Dash) == 4:
		style = "dashDot"
	case lowW == "dotdotdash" || len(st.Dash) >= 6:
		style = "dashDotDot"
	case st.Width >= 2.0:
		style = "thick"
	case st.Width >= 1.3:
		style = "medium"
	case st.Width <= 0.45:
		style = "hair"
	}
	return &CellBorder{
		Style: style,
		Color: &col,
	}
}

// interopSheetFormulaText 判断单元格是否存在可复制公式并返回带前导等号的公式文本
// 入参: cell 源Excel单元格, opt 互转配置
// 返回: string 带等号公式文本, bool 是否按公式输出
func interopSheetFormulaText(cell Cell, opt InteropOptions) (string, bool) {
	if !opt.CopyFormulas {
		return "", false
	}
	f := strings.TrimSpace(cell.Formula)
	if f == "" {
		return "", false
	}
	return "=" + strings.TrimPrefix(f, "="), true
}

// interopBuildWordCellBlocks 从Excel单元格构造WordBlock切片并按InteropOptions控制样式与公式
// 入参: sheet 源工作表指针, cell 单元格值, st 生效单元格样式, opt 互转配置
// 返回: []WordBlock 转换后的Word单元格块内容切片
func interopBuildWordCellBlocks(sheet *Sheet, cell Cell, st *CellStyle, opt InteropOptions) []WordBlock {
	formulaTxt, useFormula := interopSheetFormulaText(cell, opt)
	if opt.ExcludeStyles {
		txt := formulaTxt
		if !useFormula {
			if len(cell.RichText) > 0 {
				var sb strings.Builder
				for _, rr := range cell.RichText {
					sb.WriteString(rr.Text)
				}
				txt = sb.String()
			} else {
				fmtCell := cell
				if fmtCell.Style == nil {
					fmtCell.Style = st
				}
				txt = FormatCellValue(fmtCell, sheet != nil && sheet.date1904)
			}
		}
		lines := strings.Split(txt, "\n")
		blocks := make([]WordBlock, 0, len(lines))
		for _, ln := range lines {
			blocks = append(blocks, WordBlock{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Runs: []WordRun{{Text: ln, LinkURI: cell.LinkURI}},
				},
			})
		}
		return blocks
	}
	align := interopExcelHAlignToAlign("", cell.Type)
	defFam := "Calibri"
	defSize := interopDefaultFontSizePt
	defBold, defItalic, defUnder, defStrike := false, false, false, false
	defColor := gfxgo.Black
	hasDefColor := false
	if st != nil {
		align = interopExcelHAlignToAlign(st.Align, cell.Type)
		if st.FontFamily != "" {
			defFam = st.FontFamily
		}
		if st.FontSize > 0 {
			defSize = st.FontSize
		}
		defBold = st.Bold
		defItalic = st.Italic
		defUnder = st.Underline
		defStrike = st.Strikeout
		if st.FontColor != nil {
			defColor = *st.FontColor
			hasDefColor = true
		}
	}
	if !useFormula && len(cell.RichText) > 0 {
		runs := make([]WordRun, 0, len(cell.RichText))
		for _, rr := range cell.RichText {
			fam := rr.FontFamily
			if fam == "" {
				fam = defFam
			}
			sz := rr.FontSize
			if sz <= 0 {
				sz = defSize
			}
			col := defColor
			hasCol := hasDefColor
			if rr.Color != nil {
				col = *rr.Color
				hasCol = true
			}
			rn := WordRun{
				Text:           rr.Text,
				FontFamily:     fam,
				FontSize:       sz,
				Bold:           rr.Bold,
				ExplicitBold:   rr.Bold,
				Italic:         rr.Italic,
				ExplicitItalic: rr.Italic,
				Underline:      rr.Underline,
				UnderlineStyle: rr.UnderlineStyle,
				Strikeout:      rr.Strikeout,
				Superscript:    strings.EqualFold(rr.FontBaseline, "superscript"),
				Subscript:      strings.EqualFold(rr.FontBaseline, "subscript"),
				Color:          col,
				LinkURI:        cell.LinkURI,
			}
			if hasCol {
				rn.hasExplicitColor = true
				rn.directColor = true
			}
			runs = append(runs, rn)
		}
		return []WordBlock{{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				Align:         align,
				ExplicitAlign: true,
				Runs:          runs,
			},
		}}
	}
	txt := formulaTxt
	if !useFormula {
		fmtCell := cell
		if fmtCell.Style == nil {
			fmtCell.Style = st
		}
		txt = FormatCellValue(fmtCell, sheet != nil && sheet.date1904)
	}
	if cell.NumColor != nil {
		defColor = *cell.NumColor
		hasDefColor = true
	}
	lines := strings.Split(txt, "\n")
	blocks := make([]WordBlock, 0, len(lines))
	for _, ln := range lines {
		rn := WordRun{
			Text:           ln,
			FontFamily:     defFam,
			FontSize:       defSize,
			Bold:           defBold,
			ExplicitBold:   defBold,
			Italic:         defItalic,
			ExplicitItalic: defItalic,
			Underline:      defUnder,
			Strikeout:      defStrike,
			Color:          defColor,
			LinkURI:        cell.LinkURI,
		}
		if hasDefColor {
			rn.hasExplicitColor = true
			rn.directColor = true
		}
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				Align:         align,
				ExplicitAlign: true,
				Runs:          []WordRun{rn},
			},
		})
	}
	return blocks
}

// interopBuildSlideCellParagraphs 从Excel单元格构造PPTX表格段落列表与纯文本并按InteropOptions控制样式与公式
// 入参: sheet 源工作表指针, cell 单元格值, st 生效单元格样式, opt 互转配置
// 返回: []SlideParagraph 富文本段落切片, string 合并纯文本
func interopBuildSlideCellParagraphs(sheet *Sheet, cell Cell, st *CellStyle, opt InteropOptions) ([]SlideParagraph, string) {
	formulaTxt, useFormula := interopSheetFormulaText(cell, opt)
	if opt.ExcludeStyles {
		txt := formulaTxt
		if !useFormula {
			if len(cell.RichText) > 0 {
				var sb strings.Builder
				for _, rr := range cell.RichText {
					sb.WriteString(rr.Text)
				}
				txt = sb.String()
			} else {
				fmtCell := cell
				if fmtCell.Style == nil {
					fmtCell.Style = st
				}
				txt = FormatCellValue(fmtCell, sheet != nil && sheet.date1904)
			}
		}
		lines := strings.Split(txt, "\n")
		paras := make([]SlideParagraph, len(lines))
		for i, ln := range lines {
			paras[i] = SlideParagraph{
				Runs: []SlideRun{{Text: ln, LinkURI: cell.LinkURI}},
			}
		}
		return paras, txt
	}
	align := interopExcelHAlignToAlign("", cell.Type)
	defFam := "Calibri"
	defSize := interopDefaultFontSizePt
	defBold, defItalic, defUnder, defStrike := false, false, false, false
	defColor := gfxgo.Black
	if st != nil {
		align = interopExcelHAlignToAlign(st.Align, cell.Type)
		if st.FontFamily != "" {
			defFam = st.FontFamily
		}
		if st.FontSize > 0 {
			defSize = st.FontSize
		}
		defBold = st.Bold
		defItalic = st.Italic
		defUnder = st.Underline
		defStrike = st.Strikeout
		if st.FontColor != nil {
			defColor = *st.FontColor
		}
	}
	if !useFormula && len(cell.RichText) > 0 {
		var plain strings.Builder
		runs := make([]SlideRun, 0, len(cell.RichText))
		for _, rr := range cell.RichText {
			plain.WriteString(rr.Text)
			fam := rr.FontFamily
			if fam == "" {
				fam = defFam
			}
			sz := rr.FontSize
			if sz <= 0 {
				sz = defSize
			}
			col := defColor
			if rr.Color != nil {
				col = *rr.Color
			}
			base := 0.0
			if strings.EqualFold(rr.FontBaseline, "superscript") {
				base = 0.3
			} else if strings.EqualFold(rr.FontBaseline, "subscript") {
				base = -0.25
			}
			runs = append(runs, SlideRun{
				Text:           rr.Text,
				FontFamily:     fam,
				FontSize:       sz,
				Bold:           rr.Bold,
				ExplicitBold:   rr.Bold,
				Italic:         rr.Italic,
				ExplicitItalic: rr.Italic,
				Underline:      rr.Underline,
				UnderlineStyle: rr.UnderlineStyle,
				Strikeout:      rr.Strikeout,
				Baseline:       base,
				Color:          col,
				LinkURI:        cell.LinkURI,
			})
		}
		return []SlideParagraph{{Align: align, Runs: runs}}, plain.String()
	}
	txt := formulaTxt
	if !useFormula {
		fmtCell := cell
		if fmtCell.Style == nil {
			fmtCell.Style = st
		}
		txt = FormatCellValue(fmtCell, sheet != nil && sheet.date1904)
	}
	if cell.NumColor != nil {
		defColor = *cell.NumColor
	}
	lines := strings.Split(txt, "\n")
	paras := make([]SlideParagraph, len(lines))
	for i, ln := range lines {
		paras[i] = SlideParagraph{
			Align: align,
			Runs: []SlideRun{{
				Text:           ln,
				FontFamily:     defFam,
				FontSize:       defSize,
				Bold:           defBold,
				ExplicitBold:   defBold,
				Italic:         defItalic,
				ExplicitItalic: defItalic,
				Underline:      defUnder,
				Strikeout:      defStrike,
				Color:          defColor,
				LinkURI:        cell.LinkURI,
			}},
		}
	}
	return paras, txt
}

// interopWordFormulaExpr 提取WordRun.FieldInstr中的原生Word公式域表达式（去除前导等号与域格式开关）
// 入参: rn 源WordRun片段
// 返回: string 规范化后的公式表达式, bool 是否为有效公式域
func interopWordFormulaExpr(rn WordRun) (string, bool) {
	if rn.DeletedFieldInstr || strings.TrimSpace(rn.FieldInstr) == "" {
		return "", false
	}
	fp := docxParseFieldInstruction(rn.FieldInstr)
	if fp.cmd != "=" || len(fp.args) == 0 {
		return "", false
	}
	expr := strings.TrimSpace(fp.args[0])
	if expr == "" {
		return "", false
	}
	return expr, true
}

// interopTranslateWordTableFormula 将Word表格公式中的ABOVE/BELOW/LEFT/RIGHT相对位置关键字转换为目标工作表A1区域引用
// 入参: expr 原始公式表达式, startRow 目标表起始0基行号, startCol 目标表起始0基列号, relRow 单元格相对行号, relCol 单元格相对列号, nRows 表格总行数, nCols 表格总列数
// 返回: string 转换后的工作表公式表达式
func interopTranslateWordTableFormula(expr string, startRow, startCol, relRow, relCol, nRows, nCols int) string {
	if expr == "" {
		return ""
	}
	isIdentByte := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' || c == '!'
	}
	var out strings.Builder
	out.Grow(len(expr))
	inQuote := false
	for i := 0; i < len(expr); {
		ch := expr[i]
		if ch == '"' {
			inQuote = !inQuote
			out.WriteByte(ch)
			i++
			continue
		}
		if !inQuote && ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z')) && (i == 0 || !isIdentByte(expr[i-1])) {
			j := i + 1
			for j < len(expr) && isIdentByte(expr[j]) {
				j++
			}
			word := expr[i:j]
			nextNonSpace := j
			for nextNonSpace < len(expr) && (expr[nextNonSpace] == ' ' || expr[nextNonSpace] == '\t') {
				nextNonSpace++
			}
			isFuncCall := nextNonSpace < len(expr) && expr[nextNonSpace] == '('
			if !isFuncCall {
				replaced := ""
				switch strings.ToUpper(word) {
				case "ABOVE":
					if relRow > 0 {
						replaced = xlsxFormatRangeRef(CellRange{StartRow: startRow, StartCol: startCol + relCol, EndRow: startRow + relRow - 1, EndCol: startCol + relCol})
					}
				case "BELOW":
					if relRow+1 < nRows {
						replaced = xlsxFormatRangeRef(CellRange{StartRow: startRow + relRow + 1, StartCol: startCol + relCol, EndRow: startRow + nRows - 1, EndCol: startCol + relCol})
					}
				case "LEFT":
					if relCol > 0 {
						replaced = xlsxFormatRangeRef(CellRange{StartRow: startRow + relRow, StartCol: startCol, EndRow: startRow + relRow, EndCol: startCol + relCol - 1})
					}
				case "RIGHT":
					if relCol+1 < nCols {
						replaced = xlsxFormatRangeRef(CellRange{StartRow: startRow + relRow, StartCol: startCol + relCol + 1, EndRow: startRow + relRow, EndCol: startCol + nCols - 1})
					}
				}
				if replaced != "" {
					out.WriteString(replaced)
					i = j
					continue
				}
			}
			out.WriteString(word)
			i = j
			continue
		}
		out.WriteByte(ch)
		i++
	}
	return out.String()
}

// interopWordSDTCheckboxGlyph 提取复选框类型WordSDT的展示字符
// 入参: sdt 内容控件指针
// 返回: string 复选框展示字符，非复选框返回空串
func interopWordSDTCheckboxGlyph(sdt *WordSDT) string {
	if sdt == nil || !strings.EqualFold(strings.TrimSpace(sdt.Type), "checkbox") {
		return ""
	}
	if sdt.Checked {
		if g := strings.TrimSpace(sdt.CheckedGlyph); g != "" {
			return g
		}
		return "☑"
	}
	if g := strings.TrimSpace(sdt.UncheckedGlyph); g != "" {
		return g
	}
	return "☐"
}

// interopExpandWordRuns 递归展开Run切片中的行内WordSDT内容控件并防范循环指针引用
// 入参: runs 原始Run切片, visited 已访问WordSDT指针集合, out 展开后的Run收集切片指针
func interopExpandWordRuns(runs []WordRun, visited map[*WordSDT]bool, out *[]WordRun) {
	for i := range runs {
		rn := runs[i]
		if rn.SDT != nil {
			if visited[rn.SDT] {
				continue
			}
			visited[rn.SDT] = true
			before := len(*out)
			if len(rn.SDT.Runs) > 0 {
				interopExpandWordRuns(rn.SDT.Runs, visited, out)
			} else if len(rn.SDT.Blocks) > 0 {
				subParas := interopCollectWordBlocksParagraphs(rn.SDT.Blocks, visited)
				for pi, sp := range subParas {
					if pi > 0 {
						*out = append(*out, WordRun{Text: "\n"})
					}
					if sp != nil {
						interopExpandWordRuns(sp.Runs, visited, out)
					}
				}
			} else if glyph := interopWordSDTCheckboxGlyph(rn.SDT); glyph != "" {
				cp := rn
				cp.SDT = nil
				cp.Text = glyph
				*out = append(*out, cp)
			}
			if rn.LinkURI != "" {
				for k := before; k < len(*out); k++ {
					if (*out)[k].LinkURI == "" {
						(*out)[k].LinkURI = rn.LinkURI
					}
				}
			}
			if len(*out) == before && (rn.Text != "" || strings.TrimSpace(rn.FieldInstr) != "") {
				cp := rn
				cp.SDT = nil
				*out = append(*out, cp)
			}
			delete(visited, rn.SDT)
			continue
		}
		*out = append(*out, rn)
	}
}

// interopCollectWordBlocksParagraphs 递归提取Word单元格块列表中的全部段落（含块级与嵌套WordSDT及AltChunk）
// 入参: blocks Word块列表, visited 已访问WordSDT指针集合
// 返回: []*WordParagraph 展开后的有序段落指针切片
func interopCollectWordBlocksParagraphs(blocks []WordBlock, visited map[*WordSDT]bool) []*WordParagraph {
	var out []*WordParagraph
	for _, blk := range blocks {
		if blk.Paragraph != nil {
			out = append(out, blk.Paragraph)
			continue
		}
		if blk.SDT != nil {
			if visited[blk.SDT] {
				continue
			}
			visited[blk.SDT] = true
			if len(blk.SDT.Blocks) > 0 {
				out = append(out, interopCollectWordBlocksParagraphs(blk.SDT.Blocks, visited)...)
			} else if len(blk.SDT.Runs) > 0 {
				out = append(out, &WordParagraph{Runs: blk.SDT.Runs})
			} else if glyph := interopWordSDTCheckboxGlyph(blk.SDT); glyph != "" {
				out = append(out, &WordParagraph{Runs: []WordRun{{Text: glyph}}})
			}
			delete(visited, blk.SDT)
			continue
		}
		if blk.AltChunk != nil && len(blk.AltChunk.Blocks) > 0 {
			out = append(out, interopCollectWordBlocksParagraphs(blk.AltChunk.Blocks, visited)...)
			continue
		}
		if blk.Table != nil {
			if plain := strings.TrimSpace(docxBlocksPlainText([]WordBlock{blk})); plain != "" {
				for _, ln := range strings.Split(plain, "\n") {
					out = append(out, &WordParagraph{Runs: []WordRun{{Text: ln}}})
				}
			}
		}
	}
	return out
}

// interopWordBlocksHaveContent 判断Word单元格块列表（含递归SDT与公式域）是否包含可见文本或公式内容
// 入参: blocks Word块列表
// 返回: bool 是否包含有效内容
func interopWordBlocksHaveContent(blocks []WordBlock) bool {
	visited := make(map[*WordSDT]bool)
	paras := interopCollectWordBlocksParagraphs(blocks, visited)
	for _, p := range paras {
		if p == nil {
			continue
		}
		var expanded []WordRun
		interopExpandWordRuns(p.Runs, visited, &expanded)
		for _, rn := range expanded {
			if strings.TrimSpace(rn.Text) != "" {
				return true
			}
			if _, ok := interopWordFormulaExpr(rn); ok {
				return true
			}
		}
	}
	return false
}

// interopWordCellToSheetCell 将单个WordTableCell的内容、富文本、公式域、SDT与样式映射为Excel Cell结构
// 入参: wCell 源Word单元格值, opt 互转配置
// 返回: Cell 目标Excel单元格结构
func interopWordCellToSheetCell(wCell WordTableCell, opt InteropOptions) Cell {
	var textParts []string
	var richRuns []CellRichRun
	var firstRun *WordRun
	align := ""
	multiStyled := false
	linkURI := ""
	formulaExpr := ""
	formulaCount := 0
	hasNonFormulaText := false
	visited := make(map[*WordSDT]bool)
	paras := interopCollectWordBlocksParagraphs(wCell.Blocks, visited)
	for _, p := range paras {
		if p == nil {
			continue
		}
		if align == "" && p.Align != "" {
			align = p.Align
		}
		var expanded []WordRun
		interopExpandWordRuns(p.Runs, visited, &expanded)
		var lineSB strings.Builder
		if len(textParts) > 0 && len(richRuns) > 0 {
			richRuns = append(richRuns, CellRichRun{Text: "\n"})
		}
		for ri := range expanded {
			rn := &expanded[ri]
			expr, isFormula := interopWordFormulaExpr(*rn)
			txt := rn.Text
			if isFormula {
				formulaCount++
				formulaExpr = expr
				if txt == "" && !opt.CopyFormulas {
					txt = "=" + expr
				}
			} else if strings.TrimSpace(txt) != "" {
				hasNonFormulaText = true
			}
			if txt == "" {
				if isFormula && firstRun == nil {
					cp := *rn
					firstRun = &cp
				}
				if linkURI == "" && rn.LinkURI != "" {
					linkURI = rn.LinkURI
				}
				continue
			}
			lineSB.WriteString(txt)
			if linkURI == "" && rn.LinkURI != "" {
				linkURI = rn.LinkURI
			}
			if firstRun == nil {
				cp := *rn
				firstRun = &cp
			} else if rn.Bold != firstRun.Bold || rn.Italic != firstRun.Italic || rn.FontFamily != firstRun.FontFamily || rn.FontSize != firstRun.FontSize || rn.Color != firstRun.Color {
				multiStyled = true
			}
			if !opt.ExcludeStyles {
				var colPtr *gfxgo.Color
				if rn.Color.A > 0 {
					c := rn.Color
					colPtr = &c
				}
				va := ""
				if rn.Superscript {
					va = "superscript"
				} else if rn.Subscript {
					va = "subscript"
				}
				richRuns = append(richRuns, CellRichRun{
					Text:           txt,
					FontFamily:     rn.FontFamily,
					FontSize:       rn.FontSize,
					Bold:           rn.Bold,
					Italic:         rn.Italic,
					Underline:      rn.Underline,
					UnderlineStyle: rn.UnderlineStyle,
					Strikeout:      rn.Strikeout,
					FontBaseline:   va,
					Color:          colPtr,
				})
			}
		}
		textParts = append(textParts, lineSB.String())
	}
	fullText := strings.Join(textParts, "\n")
	var st *CellStyle
	hasStyle := false
	ensureStyle := func() *CellStyle {
		if st == nil {
			st = &CellStyle{}
		}
		hasStyle = true
		return st
	}
	if !opt.ExcludeStyles {
		s := ensureStyle()
		s.WrapText = len(textParts) > 1 || strings.Contains(fullText, "\n")
		if firstRun != nil {
			s.FontFamily = firstRun.FontFamily
			s.FontSize = firstRun.FontSize
			s.Bold = firstRun.Bold
			s.Italic = firstRun.Italic
			s.Underline = firstRun.Underline
			s.UnderlineStyle = firstRun.UnderlineStyle
			s.Strikeout = firstRun.Strikeout
			if firstRun.Color.A > 0 {
				c := firstRun.Color
				s.FontColor = &c
			}
		}
		if ha := interopNormalizeHAlign(align); ha != "" {
			s.Align = ha
		}
		switch strings.ToLower(strings.TrimSpace(wCell.VerticalAlign)) {
		case "top":
			s.VerticalAlign = "top"
		case "bottom":
			s.VerticalAlign = "bottom"
		case "center", "middle":
			s.VerticalAlign = "center"
		}
		if wCell.Shading != nil {
			fc := *wCell.Shading
			s.FillColor = &fc
			s.FillPattern = "solid"
		} else if wCell.ShadingPaint != nil && wCell.ShadingPaint.Kind == ScenePaintSolid {
			fc := wCell.ShadingPaint.Color
			s.FillColor = &fc
			s.FillPattern = "solid"
		}
	}
	if !opt.ExcludeBorders {
		for b := 0; b < 4; b++ {
			if cb := interopStrokeToCellBorder(wCell.Borders[b], wCell.BorderStyles[b]); cb != nil {
				ensureStyle().Borders[b] = cb
			}
		}
		if wCell.DiagTLBR != nil {
			if cb := interopStrokeToCellBorder(wCell.DiagTLBR, wCell.DiagTLBRStyle); cb != nil {
				s := ensureStyle()
				s.Diagonal = cb
				s.DiagonalDown = true
			}
		}
		if wCell.DiagBLTR != nil {
			if cb := interopStrokeToCellBorder(wCell.DiagBLTR, wCell.DiagBLTRStyle); cb != nil {
				s := ensureStyle()
				if s.Diagonal == nil {
					s.Diagonal = cb
				}
				s.DiagonalUp = true
			}
		}
	}
	cell := Cell{
		Type:    CellString,
		Raw:     fullText,
		Text:    fullText,
		LinkURI: linkURI,
	}
	if hasStyle {
		cell.Style = st
	}
	if opt.CopyFormulas && formulaCount == 1 && !hasNonFormulaText && formulaExpr != "" {
		cell.Formula = formulaExpr
		cell.FormulaSharedIndex = -1
		cell.DynamicArray = xlsxFormulaHasDynamicArrayFunc(formulaExpr)
		trimmed := strings.TrimSpace(fullText)
		if trimmed == "" || strings.HasPrefix(trimmed, "=") || strings.Contains(fullText, "\n") {
			cell.Type = CellEmpty
			cell.Raw = ""
			cell.Text = ""
		} else if interopIsExcelNumericLiteral(trimmed) {
			cell.Type = CellNumber
			cell.Raw = trimmed
			cell.Text = trimmed
		}
		return cell
	}
	if trimmed := strings.TrimSpace(fullText); opt.CopyFormulas && strings.HasPrefix(trimmed, "=") && !strings.Contains(trimmed, "\n") {
		if expr := strings.TrimSpace(strings.TrimPrefix(trimmed, "=")); expr != "" {
			cell.Type = CellEmpty
			cell.Raw = ""
			cell.Text = ""
			cell.Formula = expr
			cell.FormulaSharedIndex = -1
			cell.DynamicArray = xlsxFormulaHasDynamicArrayFunc(expr)
			return cell
		}
	}
	if !opt.ExcludeStyles && multiStyled && len(richRuns) > 1 {
		cell.RichText = richRuns
	} else if trimmed := strings.TrimSpace(fullText); trimmed != "" && !strings.Contains(fullText, "\n") {
		if interopIsExcelNumericLiteral(trimmed) {
			cell.Type = CellNumber
			cell.Raw = trimmed
		}
	}
	return cell
}

// interopSlideCellToSheetCell 将单个SlideTableCell的内容、富文本、公式与样式映射为Excel Cell结构
// 入参: sCell 源幻灯片单元格值, opt 互转配置
// 返回: Cell 目标Excel单元格结构
func interopSlideCellToSheetCell(sCell SlideTableCell, opt InteropOptions) Cell {
	var textParts []string
	var richRuns []CellRichRun
	var firstRun *SlideRun
	var firstColor gfxgo.Color
	align := ""
	multiStyled := false
	linkURI := ""
	slideRunColor := func(rn *SlideRun) gfxgo.Color {
		if rn.Color.A > 0 {
			return rn.Color
		}
		if rn.Fill != nil && rn.Fill.Kind == ScenePaintSolid && rn.Fill.Color.A > 0 {
			return rn.Fill.Color
		}
		return gfxgo.Color{}
	}
	for pi := range sCell.Paragraphs {
		p := &sCell.Paragraphs[pi]
		if align == "" && p.Align != "" {
			align = p.Align
		}
		var lineSB strings.Builder
		if len(textParts) > 0 && len(richRuns) > 0 {
			richRuns = append(richRuns, CellRichRun{Text: "\n"})
		}
		for ri := range p.Runs {
			rn := &p.Runs[ri]
			if rn.Text == "" {
				continue
			}
			lineSB.WriteString(rn.Text)
			if linkURI == "" && rn.LinkURI != "" {
				linkURI = rn.LinkURI
			}
			rc := slideRunColor(rn)
			if firstRun == nil {
				cp := *rn
				firstRun = &cp
				firstColor = rc
			} else if rn.Bold != firstRun.Bold || rn.Italic != firstRun.Italic || rn.FontFamily != firstRun.FontFamily || rn.FontSize != firstRun.FontSize || rc != firstColor {
				multiStyled = true
			}
			if !opt.ExcludeStyles {
				var colPtr *gfxgo.Color
				if rc.A > 0 {
					c := rc
					colPtr = &c
				}
				va := ""
				if rn.Baseline > 0 {
					va = "superscript"
				} else if rn.Baseline < 0 {
					va = "subscript"
				}
				richRuns = append(richRuns, CellRichRun{
					Text:           rn.Text,
					FontFamily:     rn.FontFamily,
					FontSize:       rn.FontSize,
					Bold:           rn.Bold,
					Italic:         rn.Italic,
					Underline:      rn.Underline,
					UnderlineStyle: rn.UnderlineStyle,
					Strikeout:      rn.Strikeout,
					FontBaseline:   va,
					Color:          colPtr,
				})
			}
		}
		textParts = append(textParts, lineSB.String())
	}
	fullText := strings.Join(textParts, "\n")
	if fullText == "" && sCell.Text != "" {
		fullText = sCell.Text
		textParts = strings.Split(fullText, "\n")
	}
	var st *CellStyle
	hasStyle := false
	ensureStyle := func() *CellStyle {
		if st == nil {
			st = &CellStyle{}
		}
		hasStyle = true
		return st
	}
	if !opt.ExcludeStyles {
		s := ensureStyle()
		s.WrapText = len(textParts) > 1 || strings.Contains(fullText, "\n")
		if firstRun != nil {
			s.FontFamily = firstRun.FontFamily
			s.FontSize = firstRun.FontSize
			s.Bold = firstRun.Bold
			s.Italic = firstRun.Italic
			s.Underline = firstRun.Underline
			s.UnderlineStyle = firstRun.UnderlineStyle
			s.Strikeout = firstRun.Strikeout
			if firstColor.A > 0 {
				c := firstColor
				s.FontColor = &c
			}
		}
		if ha := interopNormalizeHAlign(align); ha != "" {
			s.Align = ha
		}
		switch strings.ToLower(strings.TrimSpace(sCell.TextVerticalAlign)) {
		case "t", "top":
			s.VerticalAlign = "top"
		case "b", "bottom":
			s.VerticalAlign = "bottom"
		case "ctr", "center", "middle":
			s.VerticalAlign = "center"
		}
		if !sCell.NoFill {
			if sCell.Fill != nil {
				fc := *sCell.Fill
				s.FillColor = &fc
				s.FillPattern = "solid"
			} else if sCell.FillPaint != nil {
				if sCell.FillPaint.Kind == ScenePaintSolid {
					fc := sCell.FillPaint.Color
					s.FillColor = &fc
					s.FillPattern = "solid"
				} else if len(sCell.FillPaint.Stops) > 0 {
					fc := sCell.FillPaint.Stops[0].Color
					s.FillColor = &fc
					s.FillPattern = "solid"
				}
			}
		}
	}
	if !opt.ExcludeBorders {
		for b := 0; b < 4; b++ {
			if cb := interopStrokeToCellBorder(sCell.Borders[b], ""); cb != nil {
				ensureStyle().Borders[b] = cb
			}
		}
		if sCell.DiagTLBR != nil {
			if cb := interopStrokeToCellBorder(sCell.DiagTLBR, ""); cb != nil {
				s := ensureStyle()
				s.Diagonal = cb
				s.DiagonalDown = true
			}
		}
		if sCell.DiagBLTR != nil {
			if cb := interopStrokeToCellBorder(sCell.DiagBLTR, ""); cb != nil {
				s := ensureStyle()
				if s.Diagonal == nil {
					s.Diagonal = cb
				}
				s.DiagonalUp = true
			}
		}
	}
	cell := Cell{
		Type:    CellString,
		Raw:     fullText,
		Text:    fullText,
		LinkURI: linkURI,
	}
	if hasStyle {
		cell.Style = st
	}
	if trimmed := strings.TrimSpace(fullText); opt.CopyFormulas && strings.HasPrefix(trimmed, "=") && !strings.Contains(trimmed, "\n") {
		if expr := strings.TrimSpace(strings.TrimPrefix(trimmed, "=")); expr != "" {
			cell.Type = CellEmpty
			cell.Raw = ""
			cell.Text = ""
			cell.Formula = expr
			cell.FormulaSharedIndex = -1
			cell.DynamicArray = xlsxFormulaHasDynamicArrayFunc(expr)
			return cell
		}
	}
	if !opt.ExcludeStyles && multiStyled && len(richRuns) > 1 {
		cell.RichText = richRuns
	} else if trimmed := strings.TrimSpace(fullText); trimmed != "" && !strings.Contains(fullText, "\n") {
		if interopIsExcelNumericLiteral(trimmed) {
			cell.Type = CellNumber
			cell.Raw = trimmed
		}
	}
	return cell
}

// interopWordCellToSlideCell 将单个WordTableCell转换为SlideTableCell并按InteropOptions控制样式与边框
// 入参: wCell 源Word单元格值, opt 互转配置
// 返回: SlideTableCell 目标幻灯片单元格值
func interopWordCellToSlideCell(wCell WordTableCell, opt InteropOptions) SlideTableCell {
	pad := [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR}
	for i := 0; i < 4; i++ {
		if wCell.HasPadding[i] {
			pad[i] = wCell.Padding[i]
		}
	}
	sCell := SlideTableCell{
		RowSpan:           1,
		ColSpan:           1,
		TextVerticalAlign: "middle",
		Padding:           pad,
	}
	if !opt.ExcludeStyles {
		sCell.TextVerticalAlign = interopNormalizeVAlignSlide(wCell.VerticalAlign)
		if wCell.ShadingPaint != nil && wCell.ShadingPaint.Kind != ScenePaintNone {
			sCell.FillPaint = cloneScenePaintPtr(wCell.ShadingPaint)
			if wCell.Shading != nil {
				fc := *wCell.Shading
				sCell.Fill = &fc
			} else if wCell.ShadingPaint.Kind == ScenePaintSolid {
				fc := wCell.ShadingPaint.Color
				sCell.Fill = &fc
			} else if len(wCell.ShadingPaint.Stops) > 0 {
				fc := wCell.ShadingPaint.Stops[0].Color
				sCell.Fill = &fc
			}
		} else if wCell.Shading != nil {
			fc := *wCell.Shading
			sCell.Fill = &fc
			sp := SolidScenePaint(fc)
			sCell.FillPaint = &sp
		}
	}
	if !opt.ExcludeBorders {
		for b := 0; b < 4; b++ {
			if wCell.Borders[b] != nil {
				sCell.Borders[b] = cloneSceneStrokePtr(wCell.Borders[b])
			}
		}
		if wCell.DiagTLBR != nil {
			sCell.DiagTLBR = cloneSceneStrokePtr(wCell.DiagTLBR)
		}
		if wCell.DiagBLTR != nil {
			sCell.DiagBLTR = cloneSceneStrokePtr(wCell.DiagBLTR)
		}
	}
	var paras []SlideParagraph
	var textParts []string
	visited := make(map[*WordSDT]bool)
	wParas := interopCollectWordBlocksParagraphs(wCell.Blocks, visited)
	for _, p := range wParas {
		if p == nil {
			continue
		}
		var expanded []WordRun
		interopExpandWordRuns(p.Runs, visited, &expanded)
		var lineSB strings.Builder
		runs := make([]SlideRun, 0, len(expanded))
		for ri := range expanded {
			rn := &expanded[ri]
			txt := rn.Text
			if expr, isFormula := interopWordFormulaExpr(*rn); isFormula {
				if opt.CopyFormulas || txt == "" {
					txt = "=" + expr
				}
			}
			lineSB.WriteString(txt)
			if opt.ExcludeStyles {
				runs = append(runs, SlideRun{Text: txt, LinkURI: rn.LinkURI})
				continue
			}
			col := rn.Color
			if col.A == 0 {
				col = gfxgo.Black
			}
			base := 0.0
			if rn.Superscript {
				base = 0.3
			} else if rn.Subscript {
				base = -0.25
			}
			sz := rn.FontSize
			if sz <= 0 {
				sz = interopDefaultFontSizePt
			}
			runs = append(runs, SlideRun{
				Text:           txt,
				FontFamily:     rn.FontFamily,
				FontEastAsia:   rn.FontEastAsia,
				FontCS:         rn.FontCS,
				FontSize:       sz,
				Bold:           rn.Bold,
				ExplicitBold:   rn.Bold || rn.ExplicitBold,
				Italic:         rn.Italic,
				ExplicitItalic: rn.Italic || rn.ExplicitItalic,
				Underline:      rn.Underline,
				UnderlineStyle: rn.UnderlineStyle,
				Strikeout:      rn.Strikeout,
				DoubleStrike:   rn.DoubleStrike,
				Baseline:       base,
				Color:          col,
				LinkURI:        rn.LinkURI,
			})
		}
		sp := SlideParagraph{Runs: runs}
		if !opt.ExcludeStyles {
			if ha := interopNormalizeHAlign(p.Align); ha != "" {
				sp.Align = ha
			}
			sp.RTL = p.RTL
		}
		paras = append(paras, sp)
		textParts = append(textParts, lineSB.String())
	}
	if len(paras) == 0 {
		plain := docxBlocksPlainText(wCell.Blocks)
		if plain != "" {
			lines := strings.Split(plain, "\n")
			for _, ln := range lines {
				paras = append(paras, SlideParagraph{Runs: []SlideRun{{Text: ln}}})
				textParts = append(textParts, ln)
			}
		}
	}
	sCell.Paragraphs = paras
	sCell.Text = strings.Join(textParts, "\n")
	return sCell
}

// interopSlideCellToWordBlocks 将单个SlideTableCell的段落或文本转换为WordBlock切片
// 入参: sCell 源幻灯片单元格值, opt 互转配置
// 返回: []WordBlock 转换后的Word单元格块切片
func interopSlideCellToWordBlocks(sCell SlideTableCell, opt InteropOptions) []WordBlock {
	var blocks []WordBlock
	hasParaText := false
	for pi := range sCell.Paragraphs {
		p := &sCell.Paragraphs[pi]
		runs := make([]WordRun, 0, len(p.Runs))
		for ri := range p.Runs {
			rn := &p.Runs[ri]
			if rn.Text != "" {
				hasParaText = true
			}
			if opt.ExcludeStyles {
				runs = append(runs, WordRun{Text: rn.Text, LinkURI: rn.LinkURI})
				continue
			}
			col := rn.Color
			if col.A == 0 && rn.Fill != nil && rn.Fill.Kind == ScenePaintSolid {
				col = rn.Fill.Color
			}
			hasCol := col.A > 0
			if !hasCol {
				col = gfxgo.Black
			}
			sz := rn.FontSize
			if sz <= 0 {
				sz = interopDefaultFontSizePt
			}
			wr := WordRun{
				Text:           rn.Text,
				FontFamily:     rn.FontFamily,
				FontEastAsia:   rn.FontEastAsia,
				FontCS:         rn.FontCS,
				FontSize:       sz,
				Bold:           rn.Bold,
				ExplicitBold:   rn.Bold || rn.ExplicitBold,
				Italic:         rn.Italic,
				ExplicitItalic: rn.Italic || rn.ExplicitItalic,
				Underline:      rn.Underline,
				UnderlineStyle: rn.UnderlineStyle,
				Strikeout:      rn.Strikeout,
				DoubleStrike:   rn.DoubleStrike,
				Superscript:    rn.Baseline > 0,
				Subscript:      rn.Baseline < 0,
				Color:          col,
				LinkURI:        rn.LinkURI,
			}
			if hasCol {
				wr.hasExplicitColor = true
				wr.directColor = true
			}
			runs = append(runs, wr)
		}
		wp := &WordParagraph{Runs: runs}
		if !opt.ExcludeStyles {
			if ha := interopNormalizeHAlign(p.Align); ha != "" {
				wp.Align = ha
				wp.ExplicitAlign = true
			}
			wp.RTL = p.RTL
		}
		blocks = append(blocks, WordBlock{Kind: "paragraph", Paragraph: wp})
	}
	if !hasParaText && sCell.Text != "" {
		lines := strings.Split(sCell.Text, "\n")
		blocks = make([]WordBlock, 0, len(lines))
		for _, ln := range lines {
			wr := WordRun{Text: ln}
			if !opt.ExcludeStyles {
				wr.FontSize = interopDefaultFontSizePt
				wr.Color = gfxgo.Black
			}
			blocks = append(blocks, WordBlock{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{wr}},
			})
		}
	}
	if len(blocks) == 0 {
		blocks = []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{}}}
	}
	return blocks
}

// interopIsExcelNumericLiteral 严格判定字符串是否为可安全无损写入Excel数值<v>的十进制字面量（拒绝NaN/Inf/十六进制/下划线/前导零编号及超过15位有效数字长串）
// 入参: s 已去首尾空白的候选文本
// 返回: bool 是否可作为Excel数值存储
func interopIsExcelNumericLiteral(s string) bool {
	if s == "" {
		return false
	}
	i := 0
	n := len(s)
	if s[i] == '+' || s[i] == '-' {
		i++
		if i >= n {
			return false
		}
	}
	intStart := i
	for i < n && s[i] >= '0' && s[i] <= '9' {
		i++
	}
	intPart := s[intStart:i]
	hasDot := false
	var fracPart string
	if i < n && s[i] == '.' {
		hasDot = true
		i++
		fracStart := i
		for i < n && s[i] >= '0' && s[i] <= '9' {
			i++
		}
		fracPart = s[fracStart:i]
	}
	if len(intPart) == 0 && len(fracPart) == 0 {
		return false
	}
	hasExp := false
	if i < n && (s[i] == 'e' || s[i] == 'E') {
		hasExp = true
		i++
		if i < n && (s[i] == '+' || s[i] == '-') {
			i++
		}
		expStart := i
		for i < n && s[i] >= '0' && s[i] <= '9' {
			i++
		}
		if i == expStart {
			return false
		}
	}
	if i != n {
		return false
	}
	if len(intPart) > 1 && intPart[0] == '0' {
		return false
	}
	if !hasDot && !hasExp && len(intPart) > 15 {
		return false
	}
	digits := intPart + fracPart
	firstNZ := -1
	lastNZ := -1
	for k := 0; k < len(digits); k++ {
		if digits[k] != '0' {
			if firstNZ < 0 {
				firstNZ = k
			}
			lastNZ = k
		}
	}
	if firstNZ >= 0 && lastNZ-firstNZ+1 > 15 {
		return false
	}
	v, err := strconv.ParseFloat(s, 64)
	return err == nil && !math.IsNaN(v) && !math.IsInf(v, 0)
}
