println "【引数】"+("-"*12)
args.each {
	println it
}
println "-"*20

def wb = loadExcel( "test.xlsx" )

def list = wb[0].getList( ["ヘッダ1","ヘッダ2","ヘッダ3"] )

println "【1回目】"
list?.each { row ->
	row.each { k,v -> println "$k=${v?.text}" }
}

println "【2回目】"
list?.each { row ->
    row.each { k,v -> println "$k=${v?.text}" }
}

wb.each { sheet ->
	println "sheet = ${sheet.sheetName}"
	sheet.each { row ->
		println "row = ${row.rowNum}"
	}
}

wb["結果"].writeTable( 0, 0, list)

wb[0].getCell(0,0).bgColor = Colors.YELLOW

wb[0].getCell(1,0).cellValue = (double)12345678

wb[0].applyTemplate(["abc":"あああ", "xxx":(4444), "date":(new Date())])

wb.updateFormula()

wb.write("test2.xlsx")



/* 
distWb.createSheet("list",list)
def newList = a | b | c    // ヘッダ
"test" | "list" | "data"   // データ


def sheet = wb.getSheetAt(0)
*/
