package net.poper.excelscript

import org.apache.poi.ss.usermodel.Workbook

abstract class ExcelDslScript extends Script {
    /**
     * Excelファイルを読み込む
     * @param filename Excelファイルのパスを含むファイル名
     * @return poiのワークブック
     */
    Workbook loadExcel(String filename) {
        Workbook.load( filename )
    }

    /**
     * Excelファイルを読み込む
     * @param filename Excelファイルのパスを含むファイル名
     * @param passwd   パスワード
     * @return poiのワークブック
     */
    Workbook loadExcel(String filename, String passwd ) {
        Workbook.load( filename, passwd )
    }
}