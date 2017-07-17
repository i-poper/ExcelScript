package net.poper.excelscript

import groovy.lang.Script
import net.poper.excelscript.trait.WorkbookExtendTrait

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.DateUtil
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.usermodel.WorkbookFactory

abstract class ExcelDslScript extends Script {
    /**
     * Excelファイルを読み込む
     * @param filename Excelファイルのパスを含むファイル名
     * @return poiのワークブック
     */
    Workbook loadExcel(String filename) {
        WorkbookFactory.create( new FileInputStream(filename)) as WorkbookExtendTrait
    }

    Workbook newWorkbook() {
        null
    }
}