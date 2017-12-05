package net.poper.excelscript.extension

import org.apache.poi.ss.formula.ptg.AreaPtgBase
import org.apache.poi.ss.formula.ptg.Ptg
import org.apache.poi.ss.formula.ptg.RefPtgBase
import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.FillPatternType
import org.apache.poi.ss.usermodel.IndexedColors
import org.apache.poi.ss.util.CellUtil

class CellExt {
    static _setValue( Cell cell, def value ) {
        if( value instanceof Cell ) {
            setCellTypeValue( cell, value )
        }
        else {
            cell.cellValue = value
        }
    }

    static setCellTypeValue( Cell cell, Cell value ) {
        switch( value.cellTypeEnum ) {
            case CellType.BOOLEAN:
                cell.cellValue = value.booleanCellValue
                break

            case CellType.ERROR:
                cell.cellErrorValue = value.errorCellValue
                break

            case CellType.FORMULA:
                _copyFormula( value, cell )
                break

            case CellType.NUMERIC:
                cell.cellValue = value.num
                break

            case CellType._NONE:
            case CellType.BLANK:
                cell.cellValue = null
                break;

            case CellType.STRING:
                cell.cellValue = value.stringCellValue
                break
        }
    }

    static void _copyFormula( Cell from, Cell to ) {
        // セルの移動差分を算出
        def diffCol = from.columnIndex - to.columnIndex
        def diffRow = from.row.rowNum - to.row.rowNum

        // コピー元のセルの数式のPTG(Parse ThinG)を取得
        def parser = from.sheet.workbook.getFormulaParser()
        Ptg[] ptgs = parser( from.cellFormula )

        // PTG 中の相対セル参照している部分を書換えたリストを生成
        ptgs = ptgs.collect {
            if( it instanceof RefPtgBase ) {
                // 参照PTGの場合
                if( it.isColRelative() ) {
                    // カラムが相対参照の場合、参照位置を書換える
                    it.column -= diffCol
                }
                if( it.isRowRelative() ) {
                    // 行が相対参照の場合、参照位置を書換える
                    it.row -= diffRow
                }
            }
            else if( it instanceof AreaPtgBase ) {
                // 領域を表すPTGの場合
                AreaPtgBase ptg = it
                if( ptg.isFirstColRelative() ) {
                    ptg.firstColumn -= diffCol
                }
                if( ptg.isLastColRelative() ) {
                    ptg.lastColumn -= diffCol
                }
                if( ptg.isFirstRowRelative() ) {
                    ptg.firstRow -= diffRow
                }
                if( ptg.isLastRowRelative() ) {
                    ptg.lastRow -= diffRow
                }
            }
            it
        }
        // PTGから数式の文字列を生成
        def renderer = to.sheet.workbook.getFormulaRenderer()
        to.cellFormula = renderer( ptgs )
    }

    static extend() {
        Cell.metaClass {
            formatter = new DataFormatter()

            getText {
                def evaluator = sheet.workbook.getCreationHelper().createFormulaEvaluator()
                formatter.formatCellValue(delegate, evaluator)
            }

            getDate { delegate.getDateCellValue() }

            getNum { delegate.getNumericCellValue() }

            getFormula { delegate.getCellFormula() }

            setBgColor { IndexedColors c ->
                CellUtil.setCellStyleProperties(delegate,
                    [ (CellUtil.FILL_FOREGROUND_COLOR): (c.index),
                        (CellUtil.FILL_PATTERN): (FillPatternType.SOLID_FOREGROUND) ])
            }

            setValue { value ->
                _setValue( delegate, value )
            }

            copyFormula { Cell to ->
                _copyFormula( delegate, to )
            }
        }
    }
}
