package net.poper.excelscript.trait

import java.util.List
import java.util.Map

import org.apache.poi.ss.usermodel.Row

import net.poper.excelscript.CellsCollection

import org.apache.poi.ss.usermodel.Cell

trait RowExtendTrait {
	Collection<Cell> getCells() {
		new CellsCollection(this)
	}
	
	Cell getCell(int index) {
		super.getCell(index) as CellExtendTrait
	}
}