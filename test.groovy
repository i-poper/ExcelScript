println "【引数】"+("-"*12)
args.each {
	println it
}
println "-"*20

def wb = loadExcel( "test.xlsx", "test" )

def list = wb[0].getList( ["ヘッダ1","ヘッダ2","ヘッダ3"] ).findAll {it["ヘッダ1"]?.text }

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
wb["結果2"].writeTable( Sheet.A1, list)

def table = wb[0].getList(1,5).findAll { it["head1"]?.text }
println "【2つめのデータ】"
table?.each { row ->
    row.each { k,v -> println "$k=${v?.text}" }
}

wb["結果3"].writeTable( 5, 2, table )

def table2 = wb[0].getList(1,5).findAll { it["head1"]?.text }
wb["結果4"].writeTable( Sheet.B3, table2 )
wb["結果"].postInsertRows( 0, 0, 1, list) { key, cell -> cell.bgColor = Colors.YELLOW }
wb["結果2"].postInsertRows( Sheet.A1, 1, list)
wb["結果5"].preInsertRows( Sheet.B2, 2, table2)


wb[0].getCell(1,0).cellValue = (double)12345678

wb[0].applyTemplate(["abc":"あああ", "xxx":(4444), "date":(new Date()), "blank":""])

wb.updateFormula()

println "Cell A1 = ${wb[0].A1.text}"
println "Cell B1 = ${wb[0].getCell(Sheet.B1).text}"

wb[0].B1.bgColor = Colors.YELLOW
wb[0].A1.bgColor = Colors.GOLD

wb[0].deleteRow(11)

wb.write("test2.xlsx")

/*
distWb.createSheet("list",list)
def newList = a | b | c    // ヘッダ
"test" | "list" | "data"   // データ
*/
