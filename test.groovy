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

wb["結果"].preInsert( 0, 0, list)
wb["結果2"].preInsert( Sheet.A1, list)

def table = wb[0].getList(1,5).findAll { it["head1"]?.text }
println "【2つめのデータ】"
table?.each { row ->
    row.each { k,v -> println "$k=${v?.text}" }
}

wb["結果3"].preInsert( 5, 2, table )

def table2 = wb[0].getList(1,5).findAll { it["head1"]?.text }
wb["結果4"].preInsert( Sheet.B3, table2 )
wb["結果"].postInsert( 0, 0, 7, list) { cell -> cell.bgColor = Colors.YELLOW }
wb["結果2"].postInsert( Sheet.A1, 7, list)
wb["結果5"].preInsert( Sheet.B2, 2, table2)


wb[0].getCell(1,0).cellValue = (double)12345678

wb[0].applyTemplate(["abc":"あああ", "xxx":(4444), "date":(new Date()), "blank":""])

wb.updateFormula()

println "Cell A1 = ${wb[0].A1.text}"
println "Cell B1 = ${wb[0].getCell(Sheet.B1).text}"

wb[0].B1.bgColor = Colors.YELLOW
wb[0].A1.bgColor = Colors.GOLD

wb[0].deleteRow(11)

println "${wb[0].sheetName} -> newname"
wb[0].sheetName = "newname"

wb.write("test2.xlsx")

Module.print()

// list = MapList.create {
//     a       | b        | c
//     "test"  | "list"   | "data"
//     "test2" | "list2"  | "data2"
// }

// println list
