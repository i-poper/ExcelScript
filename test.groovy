import org.apache.poi.ss.usermodel.Sheet

def wb = loadExcel( "test.xlsx" )

def list = wb.getSheetAt(0).getList( ["b","b2","b4"] )
list?.each { row ->
	row.each { k,v -> println "$k=$v" }
}
wb.each { sheet ->
	println "sheet = ${sheet.sheetName}"
	sheet.each { row ->
		println "row = ${row.rowNum}"
	}
}

wb.getSheetAt(0).applyTemplate([abc:"あああ", 'xxx':'20'])
wb.write("test2.xlsx")

/* 
distWb.createSheet("list",list)
def newList = a | b | c    // ヘッダ
"test" | "list" | "data"   // データ


def sheet = wb.getSheetAt(0)
*/
