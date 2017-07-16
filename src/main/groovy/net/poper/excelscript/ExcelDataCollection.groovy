package net.poper.excelscript

import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet

import net.poper.excelscript.trait.RowExtendTrait

class ExcelDataCollection extends AbstractCollection<Map<String,String>> {
	Sheet sheet
	int rowStartIndex
	int rowIndex
	Map<Integer, String> headerMap

	def ExcelDataCollection( Sheet sheet, int rowIndex, Map<Integer,String>headerMap ) {
		this.sheet = sheet
		this.rowStartIndex = rowIndex
		this.rowIndex = rowStartIndex
		this.headerMap = headerMap
	}

	@Override
	public Iterator<Map<String, String>> iterator() {
		return new Iterator<Map<String,String>>() {
					boolean hasNext() {
						rowIndex <= sheet.lastRowNum
					}

					Map<String, String> next() {
						Row row = sheet.getRow( rowIndex++ ) as RowExtendTrait
						headerMap.collectEntries { k, v ->
							[(v):row.getCell(k).text]
						}
					}
				}
	}

	@Override
	public int size() {
		return sheet.lastRowNum -  rowStartIndex
	}
}
