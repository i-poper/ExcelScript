package net.poper.excelscript

import java.util.AbstractCollection
import java.util.Iterator
import java.util.Map

import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.Row

import net.poper.excelscript.trait.CellExtendTrait

import org.apache.poi.ss.usermodel.Cell

class CellsCollection extends AbstractCollection<Row> {
	Row row
	
	def CellsCollection( Row row) {
		this.row = row
	}
	
	@Override
	public Iterator<Map<String, String>> iterator() {
		return new Iterator<Cell>() {
			int cellIndex = row.firstCellNum
		
			boolean hasNext() {
				cellIndex < row.lastCellNum
			}
			
			Cell next() {
				row.getCell(cellIndex++) as CellExtendTrait
			}
		}
	}

	@Override
	public int size() {
		return row.lastCellNum -  row.firstCellNum
	}
}
