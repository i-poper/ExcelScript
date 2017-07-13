def wb = loadExcel( "test.xlsx" )

def list = wb.getList("a","b","c")
def distWb = newWorkbook()
/* 
distWb.createSheet("list",list)
def newList = a | b | c    // ヘッダ
"test" | "list" | "data"   // データ


def sheet = wb.getSheetAt(0)
*/
