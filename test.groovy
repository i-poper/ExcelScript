import org.apache.poi.ss.usermodel.Sheet
import static org.apache.poi.ss.usermodel.IndexedColors.*

def wb = loadExcel( "test.xlsx" )

def list = wb.sheet.getList( ["b","b2","b4"] )
list?.each { row ->
	row.each { k,v -> println "$k=$v" }
}
wb.each { sheet ->
	println "sheet = ${sheet.sheetName}"
	sheet.each { row ->
		println "row = ${row.rowNum}"
	}
}

wb.sheet.getCell(0,0).bgColor = YELLOW

wb.getSheetAt(0).applyTemplate([abc:"あああ", 'xxx':'20'])
wb.write("test2.xlsx")



/* 
distWb.createSheet("list",list)
def newList = a | b | c    // ヘッダ
"test" | "list" | "data"   // データ


def sheet = wb.getSheetAt(0)
*/
