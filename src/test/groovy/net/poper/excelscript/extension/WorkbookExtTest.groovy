package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.usermodel.WorkbookFactory
import org.apache.poi.ss.util.CellUtil
import org.apache.poi.ss.util.SheetUtil

import spock.lang.Specification
import spock.lang.Unroll

class WorkbookExtTest extends Specification {
    static Workbook wb
    def setupSpec() {
        WorkbookExt.extend()
        wb = WorkbookFactory.create( new FileInputStream("test/data/test1-1.xls"))
    }

    @Unroll
    def "get Sheet by Name (#name)"( int index, String name ) {
        expect:
        wb.get(name) == wb[(index)]

        where:
        index | name
        0     | "Sheet1"
        1     | "Sheet2"
        2     | "Sheet3"
    }

    def "get Active Sheet"() {
        expect:
        wb.sheet == wb.getSheetAt( wb.getActiveSheetIndex())
    }

    def "update formula"() {
        setup:
        SheetUtil.getCell(wb[0], 2, 0 ).setCellValue(7)
        wb.updateFormula()

        expect:
        SheetUtil.getCell(wb[0], 0, 2 ).getNumericCellValue() == 10
        SheetUtil.getCell(wb[1], 0, 0 ).getNumericCellValue() == 10
        SheetUtil.getCell(wb[2], 0, 0 ).getNumericCellValue() == 10
    }

    def "load xls file"() {
        setup:
        def wb1 = Workbook.loadExcel("test/data/test1-1.xls")
        Sheet sheet = wb1[0]

        expect:
        sheet.sheetName == "Sheet1"
        wb1[1].sheetName == "Sheet2"
        wb1[2].sheetName == "Sheet3"
        CellUtil.getCell( sheet[0], 1 ).stringCellValue == "テストデータ"
        CellUtil.getCell( sheet[1], 1 ).stringCellValue == "test data"
    }

    def "load xls file with passwrod"() {
        setup:
        def wb1 = Workbook.loadExcel("test/data/test1-3.xls", "test1-3")
        Sheet sheet = wb1[0]

        expect:
        sheet.sheetName == "Sheet1"
        CellUtil.getCell( sheet[0], 1 ).stringCellValue == "テストデータ3"
        CellUtil.getCell( sheet[1], 1 ).stringCellValue == "test data 3"
    }

    def "load xlsx file"() {
        setup:
        def wb1 = Workbook.loadExcel("test/data/test1-2.xlsx")
        Sheet sheet = wb1[0]

        expect:
        sheet.sheetName == "Sheet1"
        CellUtil.getCell( sheet[0], 1 ).stringCellValue == "テストデータ2"
        CellUtil.getCell( sheet[1], 1 ).stringCellValue == "test data 2"
    }

    def "load xlsx file with passwrod"() {
        setup:
        def wb1 = Workbook.loadExcel("test/data/test1-4.xlsx", "test1-4")
        Sheet sheet = wb1[0]

        expect:
        sheet.sheetName == "Sheet1"
        CellUtil.getCell( sheet[0], 1 ).stringCellValue == "テストデータ4"
        CellUtil.getCell( sheet[1], 1 ).stringCellValue == "test data 4"
    }
}
