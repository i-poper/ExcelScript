package net.poper.excelscript

import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import spock.lang.Specification
import spock.lang.Unroll

import net.poper.poi.PoiExt

class ExcelDslScriptTest extends Specification {
    class ExcelDslScriptTestClass extends ExcelDslScript {

        @Override
        public Object run() {
            // TODO Auto-generated method stub
            return null;
        }
        
    }
    
    ExcelDslScriptTestClass script
    
    def setup() {
        PoiExt.init()
        script = new ExcelDslScriptTestClass()
    }
    
    @Unroll
    def "load excel file '#file'"(String file, int value1, String value2) {
        setup:
        Workbook wb = script.loadExcel("test/data/"+file)
        Sheet sheet = wb.getSheetAt(0)

        expect:
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()

        where:
        file             |  value1 | value2
        'test1-1.xls'    | 1       | 'テストデータ'
        'test1-2.xlsx'   | 21      | 'テストデータ2'
    }

    @Unroll
    def "load protected excel file '#file'"(String file, String pass, int value1, String value2) {
        setup:
        Workbook wb = script.loadExcel("test/data/"+file, pass)
        Sheet sheet = wb.getSheetAt(0)

        expect:
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()
        
        where:
        file             |  pass     | value1 | value2
        'test1-3.xls'    | 'test1-3' | 31     | 'テストデータ3'
        'test1-4.xlsx'   | 'test1-4' | 41     | 'テストデータ4'
    }

    @Unroll
    def "loadLW excel file '#file'"(String file, int value1, String value2) {
        setup:
        Workbook wb = script.loadExcelLW("test/data/"+file)
        Sheet sheet = wb.getSheetAt(0)

        expect:
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()

        where:
        file             |  value1 | value2
        'test1-1.xls'    | 1       | 'テストデータ'
        'test1-2.xlsx'   | 21      | 'テストデータ2'
    }

    @Unroll
    def "loadLW excel file '#file' read only"(String file, boolean readOnly, int value1, String value2) {
        setup:
        Workbook wb = script.loadExcelLW("test/data/"+file, readOnly)
        Sheet sheet = wb.getSheetAt(0)

        expect:
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()

        where:
        file             | readOnly  | value1 | value2
        'test1-1.xls'    | true      | 1      | 'テストデータ'
        'test1-2.xlsx'   | true      | 21     | 'テストデータ2'
    }

    @Unroll
    def "loadLW excel file '#file'"(String file, String pass, boolean readOnly, int value1, String value2) {
        setup:
        Workbook wb = script.loadExcelLW("test/data/"+file, readOnly, pass )
        Sheet sheet = wb.getSheetAt(0)

        expect:
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()

        where:
        file             | pass      | readOnly | value1 | value2
        'test1-1.xls'    | null      | false  | 1      | 'テストデータ'
        'test1-2.xlsx'   | null      | false  | 21     | 'テストデータ2'
        'test1-3.xls'    | 'test1-3' | false  | 31     | 'テストデータ3'
        'test1-4.xlsx'   | 'test1-4' | false  | 41     | 'テストデータ4'
        'test1-1.xls'    | null      | true   | 1      | 'テストデータ'
        'test1-2.xlsx'   | null      | true   | 21     | 'テストデータ2'
        'test1-3.xls'    | 'test1-3' | true   | 31     | 'テストデータ3'
        'test1-4.xlsx'   | 'test1-4' | true   | 41     | 'テストデータ4'
    }
}
