package net.poper.excelscript

import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet

import net.poper.excelscript.trait.RowExtendTrait

class RowsCollection extends AbstractCollection<Row> {
	private Sheet sheet
	
	 RowsCollection( Sheet sheet ) {
		this.sheet = sheet
	}
	
	@Override
	public Iterator<Map<String, String>> iterator() {
		return new Iterator<Row>() {
			int rowIndex = 0
			
			boolean hasNext() {
				rowIndex <= sheet.lastRowNum
			}
			
			Row next() {
				sheet.getRow(rowIndex++) as RowExtendTrait
			}
		}
	}

	@Override
	public int size() {
		return sheet.lastRowNum
	}

}