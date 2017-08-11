package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.DateUtil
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
                cell.cellValue = value.errorCellValue
                break

            case CellType.FORMULA:
                cell.cellValue = value.formula
                break

            case CellType.NUMERIC:
                if( DateUtil.isCellDateFormatted( cell )) {
                    cell.cellValue = value.date
                }
                else {
                    cell.cellValue = value.num
                }
                break

            case CellType._NONE:
            case CellType.BLANK:
            case CellType.STRING:
                cell.cellValue = value.stringCellValue
                break
        }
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
        }
    }
}
