package net.poper.excelscript

import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.usermodel.WorkbookFactory

abstract class ExcelDslScript extends Script {
    /**
     * Excelファイルを読み込む
     * @param filename Excelファイルのパスを含むファイル名
     * @return poiのワークブック
     */
    Workbook loadExcel(String filename) {
        WorkbookFactory.create( new FileInputStream(filename))
    }

    /**
     * Excelファイルを読み込む
     * @param filename Excelファイルのパスを含むファイル名
     * @param passwd   パスワード
     * @return poiのワークブック
     */
    Workbook loadExcel(String filename, String passwd ) {
        WorkbookFactory.create( new FileInputStream(filename), passwd )
    }
}