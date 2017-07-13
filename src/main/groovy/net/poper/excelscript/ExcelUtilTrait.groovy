package net.poper.excelscript

import org.apache.poi.ss.usermodel.Workbook

trait ExcelUtilTrait {
    /**
     * 指定したカラムが揃う行のデータを取得する
     * @param cols カラム名
     * @return レコードがMapになったList
     */
    List<Map> getList( String... cols ) {
        []
    }

    /**
     * シート名のリストを取得
     */
    List<String> getSheets() {
        []
    }
}