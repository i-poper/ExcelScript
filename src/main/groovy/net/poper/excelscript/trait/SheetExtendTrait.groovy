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
		def headers
		Row headerRow = rows.find { Row row ->
			headers = row.cells.findAll { Cell cell ->
				cell.text in cols
			}
			headers.unique(true) { Cell a,b -> a.text <=> b.text }
			cols.size == headers.size
		}
		def colmap = headers.collectEntries { [(it.columnIndex):(it.text)] }
		new ExcelDataCollection(this, headerRow.rowNum + 1, colmap)
	}
	
	Collection<Row> getRows() {
		new RowsCollection(this)
	}
}