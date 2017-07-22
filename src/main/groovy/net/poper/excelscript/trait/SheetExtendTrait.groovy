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
     * @return レコードがMapになったList。見つからなかったらnull
     */
    ExcelDataCollection getList( cols ) {
        // ヘッダーを検索
        def headers = rows.findResult { Row row ->
            // ヘッダとして指定された文字が含まれている行を探す
            def columns = row.cells.findAll { Cell cell ->
                cell.text in cols
            }
            // 重複を削除
            columns.unique(true) { Cell a,b -> a.text <=> b.text }
            // 重複を削除したうえでヘッダの数が揃ったら、その行が探していた行
            if( cols.size == columns.size ) columns
        }
        if( !headers ) return null // みつからなかったらnull
        // カラム名と値を Entry とするマップを生成
        def colmap = headers.collectEntries { [(it.columnIndex):(it.text)] }
        new ExcelDataCollection(this, headers[0].row.rowNum + 1, colmap)
    }

    /**
     * 行のコレクションを取得する
     * @return 行のコレクション
     */
    Collection<Row> getRows() {
        new RowsCollection(this)
    }
}