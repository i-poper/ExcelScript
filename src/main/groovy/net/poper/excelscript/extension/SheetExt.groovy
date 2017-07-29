package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.util.SheetUtil

import net.poper.excelscript.ExcelDataCollection

class SheetExt {
    static extend() {
        Sheet.metaClass {
            /**
             * 指定したカラムが揃う行のデータを取得する
             * @param cols カラム名
             * @return レコードがMapになったList。見つからなかったらnull
             */
            getList { List<String> cols ->
                _getList( delegate, cols )
            }

            /**
             */
            applyTemplate { Map binding ->
                _applyTemplate( delegate, binding )
            }

            getCell { int x, int y ->
                SheetUtil.getCell( delegate, y, x )
            }
        }
    }

    /**
     * 指定されたヘッダ文字列を含む行を探し、それ移行の行をコレクションとして返す
     * 
     * @param sheet 検索対象のシート
     * @param cols  ヘッダの文字列
     * @return  ヘッダ以降の行のコレクション
     */
    static _getList( Sheet sheet, List<String> cols ) {
        // ヘッダーを検索
        def headers = sheet.findResult { Row row ->
            // ヘッダとして指定された文字が含まれている行を探す
            def columns = row.findAll { Cell cell ->
                cell.text in cols
            }
            // 重複を削除
            columns.unique(true) { Cell a,b -> a.text <=> b.text }
            // 重複を削除した上でヘッダの数が揃ったら、その行が探していた行
            if( cols.size == columns.size ) columns
        }
        if( !headers ) return null // 見つからなかったらnull
        // カラム名と値を Entry とするマップを生成
        def colmap = headers.collectEntries { [(it.columnIndex):(it.text)] }
        new ExcelDataCollection(sheet, headers[0].row.rowNum + 1, colmap)
    }

    /**
     * 置き換え文字列をマップで指定し、指定のシートのセルを置き換える
     * @param sheet     変換対象のシート
     * @param binding   置き換え文字列のマップ
     * @return なし
     */
    static _applyTemplate( Sheet sheet, Map binding ) {
        sheet.each { Row row ->
            row.each { Cell cell ->
                replaceCell( cell, binding )
            }
        }
    }
    
    /**
     * セルに置換文字列があれば、マップに設定された値をセルに設定する
     * @param cell      置換対象のセル
     * @param binding   置き換え値のマップ
     * @return なし
     */
    static replaceCell( Cell cell, Map binding ) {
        if( cell.getCellTypeEnum() == CellType.STRING ) {
            def matcher = (cell.text =~ /^\$\{(.+)\}$/)
            if( matcher.find() ) {
                def value = binding[matcher[0][1]]
                if( value ) {
                    cell.cellValue = value
                }
            }
        }
    }
}