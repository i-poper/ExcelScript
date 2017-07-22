package net.poper.excelscript.trait

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import groovy.text.SimpleTemplateEngine

trait WorkbookExtendTrait {
    /**
     * シートをインデックスを指定して取得
     * 拡張機能を付加した Sheet オブジェクトを返却する
     * @param index
     * @return Sheet
     */
    Sheet getSheetAt(int index ) {
        super.getSheetAt(index) as SheetExtendTrait
    }
    
    /**
     * シートを名前を指定して取得
     * 拡張機能を付加した Sheet オブジェクトを返却する
     * @param name
     * @return Sheet
     */
    Sheet getSheet( String name ) {
        super.getSheet(name) as SheetExtendTrait
    }
    
    /**
     * シート名のリストを取得
     * 
     * @return シート名のリスト
     */
    List<String> getSheets() {
        List<String> sheets = new ArrayList<String>()
        for(int i=0; i<getNumberOfSheets(); i++ ) {
            sheets.add(getSheetAt(i).getSheetName())
        }
        sheets
    }

    /**
     */
    void applyTemplate( Map binding ) {
        sheets.each { sheetName ->
            getSheet(sheetName).rows.each { row ->
                row.chells.each { cell ->
                    replaceCell( cell, binding )
                }
            }
        }
    }

    void replaceCell( Cell cell, Map binding ) {
        String text = cell.text
        def result = new SimpleTemplateEngine(text).make(binding)
        cell.value = result.toString()
    }
}