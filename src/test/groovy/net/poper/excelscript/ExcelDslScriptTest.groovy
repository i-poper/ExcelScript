package net.poper.excelscript

import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import spock.lang.Specification
import spock.lang.Unroll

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
        script = new ExcelDslScriptTestClass()
    }
    
    @Unroll
    def "load excel file '#file'"(String file, int value1, String value2) {
        expect:
        Workbook wb = script.loadExcel("test_data/"+file)
        Sheet sheet = wb.getSheetAt(0)
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()
        
        where:
        file             |  value1 | value2
        'test1-1.xls'    | 1       | 'テストデータ'
        'test1-2.xlsx'   | 21      | 'テストデータ2'
    }

        @Unroll
    def "load protected excel file '#file'"(String file, String pass, int value1, String value2) {
        expect:
        Workbook wb = script.loadExcel("test_data/"+file, pass)
        Sheet sheet = wb.getSheetAt(0)
        value1 == sheet.getRow(0).getCell(0).getNumericCellValue()
        value2 == sheet.getRow(0).getCell(1).getStringCellValue()
        
        where:
        file             |  pass     | value1 | value2
        'test1-3.xls'    | 'test1-3' | 31      | 'テストデータ3'
        'test1-4.xlsx'   | 'test1-4' | 41      | 'テストデータ4'
    }
}
