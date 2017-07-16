def wb = loadExcel( "test.xlsx" )

def list = wb.getSheetAt(0).getList( ["b","b2","b4"] )
list.each { row ->
	println "${row}"
	row.keySet().each {
		println "$it,${row[it]}"
	}
}
def sheets = wb.getSheets()
def distWb = newWorkbook()

sheets.each{ println it}
/* 
distWb.createSheet("list",list)
def newList = a | b | c    // ヘッダ
"test" | "list" | "data"   // データ


def sheet = wb.getSheetAt(0)
*/
