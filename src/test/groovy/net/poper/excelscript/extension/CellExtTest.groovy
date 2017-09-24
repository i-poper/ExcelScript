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
    static Workbook wb
    def setupSpec() {
        ExpandoMetaClass.enableGlobally()
        WorkbookExt.extend()
        CellExt.extend()
        wb = Workbook.createXlsx()
        ["a", "b", "c"].each { wb.createSheet(it) }
        Sheet sheet = wb.a
        [
            { Cell cell -> cell.setCellValue(true) },
            { Cell cell -> cell.setCellErrorValue(FormulaError.DIV0.code) },
            { Cell cell -> cell.setCellFormula("true") },
            { Cell cell -> cell.setCellValue(10.2D) },
            { Cell cell -> cell.setCellValue(new Date()) },
            { Cell cell -> },
            { Cell cell -> cell.setCellValue("test")},
        ].eachWithIndex { closure, row ->
            Cell cell = getCell( sheet, row, 0 )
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
        CellExt.setCellTypeValue(toCell, fromCell)

        toCell.cellTypeEnum == expect

        where:
        row | expect
        0   | CellType.BOOLEAN
        1   | CellType.ERROR
        2   | CellType.FORMULA
        3   | CellType.NUMERIC
        4   | CellType.NUMERIC
        // 何故かsetCellTypeValueを呼び出すとClassNotLoadedExceptionが発生してしまうようなのでコメントアウト
        // Spock,JUnitを使用していない場合は上記Exceptionは発生しない。
        // 5   | CellType.BLANK
        6   | CellType.STRING
    }

    @Unroll
    def "set cell value #row"(int row, def value, CellType expect ) {
        expect:
        Cell toCell = getCell( wb[2], row, 0)
        CellExt._setValue( toCell, value )
        toCell.cellTypeEnum == expect

        where:
        row | value  | expect
        0   | (int)1 | CellType.NUMERIC
        1   | "test" | CellType.STRING
    }
}
