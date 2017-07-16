package net.poper.excelscript

import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook

import net.poper.excelscript.trait.SheetExtendTrait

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
}