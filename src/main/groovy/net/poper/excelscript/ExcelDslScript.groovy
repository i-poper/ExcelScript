package net.poper.excelscript

import org.apache.poi.ss.usermodel.Workbook

abstract class ExcelDslScript extends Script {
    /**
     * Excelファイルを読み込む
     * @param filename Excelファイルのパスを含むファイル名
     * @param passwd   パスワード。省略した場合はパスワードを指定しない
     * @return poiのワークブック
     */
    Workbook loadExcel(String filename, String passwd=null ) {
        Workbook.load( filename, passwd )
    }

    /**
     * Excelファイルを読み込む
     * `load` に比べてメモリの専有領域が少なく済む方式で読み込む。書き込めないExcelファイルに対して
     * `readOnly`を`true`に設定せずに開こうとすると `Exception` が発生する。
     * @param filename Excelファイルのパスを含むファイル名
     * @param readOnly 読み込み専用を指定。省略した場合は対象のファイルに書き込み権が必要
     * @param passwd   パスワード。省略した場合はパスワードを指定しない
     * @return poiのワークブック
     */
    Workbook loadExcelLW(String filename, boolean readOnly=false, String passwd=null ) {
        Workbook.loadLW( filename, readOnly, passwd )
    }
}