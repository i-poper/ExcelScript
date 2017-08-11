package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.usermodel.WorkbookFactory
import org.apache.poi.ss.util.SheetUtil

import spock.lang.Specification
import spock.lang.Unroll

class WorkbookExtTest extends Specification {
    Workbook wb
    def setup() {
        WorkbookExt.extend()
        wb = WorkbookFactory.create( new FileInputStream("test/data/test1-1.xls"))
    }

    @Unroll
    def "get Sheet at #index"( int index, String name ) {
        expect:
        wb[index].sheetName == name

        where:
        index | name
        0     | "Sheet1"
        1     | "Sheet2"
        2     | "Sheet3"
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
}
