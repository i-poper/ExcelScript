package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.util.CellReference
import org.apache.poi.ss.util.CellUtil

class SheetExt {
    static extend() {
        Sheet.metaClass {
            'static' {
                propertyMissing { String name ->
                    ( name ==~ /[A-Z]+\d+/ )? new CellReference( name ) : this[(name)]
                }
            }

            /**
             * 指定したカラムが揃う行のデータを取得する
             * @param cols カラム名
             * @return レコードがMapになったList。見つからなかったらnull
             */
            getList { List<String> cols -> _getList( delegate, cols ) }

            /**
             * 指定したセルから右を検索し、各セルをヘッダ名称と認識してデータを取得する
             * @param ref   セルの参照
             * @return      レコードがMapになったList。見つからなかったらnull
             */
            getList { CellReference ref -> _getList( delegate, ref.col, ref.row ) }

            /**
             * 指定したセルから右を検索し、各セルをヘッダ名称と認識してデータを取得する
             * @param x,y   セルの位置
             * @return      レコードがMapになったList。見つからなかったらnull
             */
            getList { int x, int y -> _getList( delegate, x, y ) }

            /**
             * テーブルのデータを指定行から挿入する
             */
            postInsert { CellReference ref, int row, Collection data, Closure c = null ->
                _postInsertRows( delegate, ref.col, ref.row, row, data, c )
            }

            postInsert { int x, int y, int row, Collection data, Closure c = null ->
                _postInsertRows( delegate, x, y, row, data, c )
            }

            /**
             * テーブルのデータを指定行から挿入する
             */
            preInsert { CellReference ref, Collection data, Closure c = null ->
                // ヘッダ行の次の行から挿入
                _preInsertRows( delegate, ref.col, ref.row, ref.row + 1, data, c )
            }

            preInsert { int x, int y, Collection data, Closure c = null ->
                _preInsertRows( delegate, x, y, y+1, data, c )
            }

            preInsert { CellReference ref, int row, Collection data, Closure c = null ->
                _preInsertRows( delegate, ref.col, ref.row, row, data, c )
            }

            preInsert { int x, int y, int row, Collection data, Closure c = null ->
                _preInsertRows( delegate, x, y, row, data, c )
            }

            /**
             * 行の削除
             */
            deleteRow {int start, int end -> _deleteRow( delegate, start, end ) }

            deleteRow {int row -> _deleteRow( delegate, row, row ) }

            /**
             */
            applyTemplate { Map binding -> _applyTemplate( delegate, binding ) }

            getCell { CellReference ref -> getCell( ref.col, ref.row ) }
            getCell { int x, int y ->
                def row = CellUtil.getRow( y, delegate )
                CellUtil.getCell( row, x )
            }

            getProperty { String name ->
                def meta = delegate.metaClass.getMetaProperty(name)
                if (meta) {
                    meta.getProperty(delegate)
                }
                else if( name ==~ /[A-Z]+\d+/ ) {
                    getCell( new CellReference( name ) )
                }
                else {
                    this[(name)]
                }
            }

            setSheetName { String name ->
                def wb = delegate.workbook
                wb.setSheetName( wb.getSheetIndex( delegate ), name )
            }
        }
    }

    /**
     * 行の削除
     */
    static _deleteRow( Sheet sheet, int start, int end ) {
        (start .. end).each {
            def row = sheet.getRow(it);
            if(row) sheet.removeRow( row )
        }
        def (st,ed) = (end>start)? new Tuple(start,end): new Tuple(end,start)
        if( ed >= sheet.lastRowNum ) return
        sheet.shiftRows( ed + 1, sheet.lastRowNum, st - ed -1 )
    }

    /**
     * テーブルのデータを指定行の前に挿入する
     *
     * @param sheet 対象シート
     * @param x     ヘッダの位置
     * @param y     ヘッダの位置
     * @param row   挿入する行の位置
     * @param table 設定するデータ Mapが１レコードとなったコレクション
     * @param closure セル単位に行う処理。引数は順に Cell, tableの対象の行のレコード, セルのヘッダ。
     * @return  なし
     */
    static _preInsertRows( Sheet sheet, int x, int y, int row, Collection<Map> table, Closure closure ) {
        sheet.shiftRows(row, sheet.lastRowNum, table.size )
        def header = headerList( sheet, x, y )
        _writeList( sheet, table, header, row + table.size, row, closure )
    }

    /**
     * テーブルのデータを指定行の後ろに挿入する
     *
     * @param sheet 対象シート
     * @param x     ヘッダの位置
     * @param y     ヘッダの位置
     * @param row   挿入する行の位置
     * @param table 設定するデータ Mapが１レコードとなったコレクション
     * @param closure セル単位に行う処理。引数は順に Cell, tableの対象の行のレコード, セルのヘッダ。
     */
    static _postInsertRows( Sheet sheet, int x, int y, int row, Collection<Map> table, Closure closure ) {
        if( row < sheet.lastRowNum ) {
            sheet.shiftRows(row+1, sheet.lastRowNum, table.size )
        }
        def header = headerList( sheet, x, y )
        _writeList( sheet, table, header, row , row + 1, closure )
    }

    static _writeList( Sheet sheet, Collection<Map> table, def header, int fromRowNum, int rowNum, Closure closure ) {
        Closure c
        if( closure ) {
            switch ( closure.getMaximumNumberOfParameters() ) {
                case 0:
                    c = { cell, row, key -> closure() }
                    break
                case 1:
                    c = { cell, row, key -> closure(cell) }
                    break;
                case 2:
                    c = { cell, row, key -> closure(cell, row) }
                    break;
                default:
                    c = { cell, row, key -> closure(cell, row, key) }
                    break;
            }
        }
        table.eachWithIndex { data, i ->
            Row fromRow = CellUtil.getRow(fromRowNum, sheet)
            if( fromRow.isFormatted() ) CellUtil.getRow( rowNum + i, sheet ).rowStyle = fromRow.rowStyle
            fromRow.each { Cell cell ->
                if( cell.cellStyle ) {
                    def toCell = sheet.getCell( cell.columnIndex, rowNum + i )
                    toCell.cellStyle = cell.cellStyle
                    // セルのタイプが式か？
                    if( cell.cellTypeEnum == CellType.FORMULA ) {
                        // 式中の参照を書き換えてコピーする
                        cell.copyFormula( toCell )
                    }
                }
            }
            header.each { col, key ->
                Cell cell = sheet.getCell(col, rowNum + i )
                if( data.containsKey( key ) ) {
                    cell.value = data[key]
                }
                c?.call( cell, data, key )
            }
        }
    }

    /**
     * 指定位置から右をヘッダ行として、データを取得する
     * @param sheet 対象シート
     * @param x     ヘッダの位置
     * @param y     ヘッダの位置
     * @return  ヘッダ以降の行のコレクション
     */
    static _getList( Sheet sheet, int x, int y ) {
        def header = headerList( sheet, x, y )
        tableToList(sheet, y+1, header)
    }

    static tableToList( Sheet sheet, int rowNum, Map header) {
        sheet.dropWhile { it.rowNum < rowNum }.collect { row ->
            header.collectEntries { k, v ->
                [(v):row.getCell(k)]
            }
        }
    }

    /**
     * 指定位置から右に向かって空セルまたは右端に到達するまでをヘッダ行として取得する
     *
     * @param sheet 検索するシート
     * @param x     ヘッダ行の位置
     * @param y     ヘッダ行の位置
     * @return  ヘッダの文字列を値、カラム位置をキーとした Map
     */
    static Map<String, Integer> headerList( Sheet sheet, int x, int y ) {
        def row = CellUtil.getRow(y, sheet)
        def header = [:]
        for( int i=x; i < row.lastCellNum ; i++ ) {
            def cell = row.getCell(i)
            if( !cell?.text ) break
                header << [(i):(cell.text)]
        }
        return header
    }

    /**
     * 指定されたヘッダ文字列を含む行を探し、それ以降の行をコレクションとして返す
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
        tableToList(sheet, headers[0].row.rowNum+1, colmap)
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
            if( matcher ) {
                if( binding.containsKey(matcher[0][1]) ) {
                    cell.value = binding[matcher[0][1]]
                }
            }
        }
    }
}