package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook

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
        ["a", "b", "c", "d"].each { wb.createSheet(it) }
    }

    def "rename sheet"() {
    setup:
    Sheet sheet = wb["a"]
    sheet.sheetName = "test"

    expect:
    sheet.sheetName == "test"
    sheet == wb["test"]
    }
}