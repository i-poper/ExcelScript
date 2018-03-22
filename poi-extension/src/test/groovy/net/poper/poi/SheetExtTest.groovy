package net.poper.poi

import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook

import net.poper.poi.CellExt
import net.poper.poi.SheetExt
import net.poper.poi.WorkbookExt
import spock.lang.Specification
import spock.lang.Unroll

class SheetExtTest extends Specification {
    static Workbook wb
    def setupSpec() {
        ExpandoMetaClass.enableGlobally()
        WorkbookExt.extend()
        CellExt.extend()
        SheetExt.extend()
        wb = Workbook.createXlsx()
    }

    def setup() {
        wb.createSheet( "a" )
    }

    def cleanup() {
        wb.removeSheetAt(0)
    }

    def "rename sheet"() {
    setup:
    Sheet sheet = wb["a"]
    sheet.sheetName = "test"

    expect:
    sheet.sheetName == "test"
    sheet == wb["test"]
    }

    def "delete last row"() {
    setup:
    Sheet sheet = wb["a"]
    (0 .. 3).each { sheet.createRow(it) }
    sheet.deleteRow(3)

    expect:
    sheet.getRow(3) == null
    sheet.lastRowNum == 2
    }

    def "delete one of the rows which is at intervals"() {
    setup:
    Sheet sheet = wb["a"]
    [ 0, 1, 2, 4 ].each { sheet.createRow(it) }
    sheet.deleteRow(2)

    expect:
    sheet.getRow(2) == null
    sheet.lastRowNum == 3
    }

    def "delete last rows"() {
    setup:
    Sheet sheet = wb["a"]
    (0 .. 5).each { sheet.createRow(it) }
    sheet.deleteRow(3, 5)

    expect:
    sheet.getRow(3) == null
    sheet.getRow(4) == null
    sheet.getRow(5) == null
    sheet.lastRowNum == 2
    }

    def "delete some of the rows which is at intervals"() {
    setup:
    Sheet sheet = wb["a"]
    [ 0, 2, 4, 6 ].each { sheet.createRow(it) }
    sheet.deleteRow(4, 2)

    expect:
    sheet.getRow(1) == null
    sheet.getRow(2) == null
    sheet.lastRowNum == 3
    }
}