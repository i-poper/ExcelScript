package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.FillPatternType
import org.apache.poi.ss.util.CellUtil

class CellExt {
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

            setBgColor { c ->
                CellUtil.setCellStyleProperty(delegate, CellUtil.FILL_FOREGROUND_COLOR, c.index)
                CellUtil.setCellStyleProperty(delegate, CellUtil.FILL_PATTERN, FillPatternType.SOLID_FOREGROUND)
            }
        }
    }
}
