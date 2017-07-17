package net.poper.excelscript.trait

import java.util.List
import java.util.Map

import org.apache.poi.ss.usermodel.Sheet
import net.poper.excelscript.ExcelDataCollection
import net.poper.excelscript.RowsCollection

import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Cell

/**
 * Sheetに機能を付加する
 * 
 * @author POPER
 *
 */
trait SheetExtendTrait {
    /**
     * 指定したカラムが揃う行のデータを取得する
     * @param cols カラム名
     * @return レコードがMapになったList
     */
	ExcelDataCollection getList( cols ) {
		// ヘッダーを検索
		def headers = rows.findResult { Row row ->
			def columns = row.cells.findAll { Cell cell ->
				cell.text in cols
			}
			columns.unique(true) { Cell a,b -> a.text <=> b.text }
			if( cols.size == columns.size ) columns
		}
		if( !headers ) return null
		def colmap = headers.collectEntries { [(it.columnIndex):(it.text)] }
		new ExcelDataCollection(this, headers[0].row.rowNum + 1, colmap)
	}
	
	Collection<Row> getRows() {
		new RowsCollection(this)
	}
}