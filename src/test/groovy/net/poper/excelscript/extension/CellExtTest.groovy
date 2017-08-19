package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.FormulaError
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.util.CellUtil
import org.apache.poi.xssf.usermodel.XSSFWorkbook

import spock.lang.Specification
import spock.lang.Unroll

class CellExtTest extends Specification {
    Workbook wb
    def setup() {
        WorkbookExt.extend()
        CellExt.extend()
        wb = new XSSFWorkbook() as Workbook
        wb.createSheet("a")
        wb.createSheet("b")
        Sheet sheet = wb.getSheet("a")
        [
            { Cell cell -> cell.setCellValue(true) },
            { Cell cell -> cell.setCellErrorValue(FormulaError.DIV0.code) },
            { Cell cell -> cell.setCellFormula("true") },
            { Cell cell -> cell.setCellValue(10.2D) },
            { Cell cell -> cell.setCellValue(new Date()) },
            { Cell cell -> },
            { Cell cell -> cell.setCellValue("test")},
        ].eachWithIndex { closure, row ->
            Cell cell =getCell( sheet, row, 0 )
            closure(cell)
        }
        getCell( wb.getSheet("b"), 5, 0 ).setCellValue("abcd")
    }

    Cell getCell( Sheet sheet, int row, int col ) {
        CellUtil.getCell(CellUtil.getRow(row, sheet), col)
    }

    @Unroll
    def "set cell value from cell(#row:#expect)"( int row, CellType expect ) {
        expect:
        Row from = CellUtil.getRow( row, wb[0] )
        Row to = CellUtil.getRow( row, wb[1] )
        Cell fromCell = CellUtil.getCell( from, 0 )
        Cell toCell = CellUtil.getCell(to, 0)
        try {
            CellExt.setCellTypeValue(toCell, fromCell)
        } catch (Exception e) {
            println "Exception発生"
        }

        toCell.cellTypeEnum == expect

        where:
        row | expect
        0   | CellType.BOOLEAN
        1   | CellType.ERROR
        2   | CellType.FORMULA
        3   | CellType.NUMERIC
        4   | CellType.NUMERIC
        5   | CellType.BLANK
        6   | CellType.STRING
    }
}
