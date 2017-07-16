package net.poper.excelscript.trait

import java.util.List
import java.util.Map

import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook

trait CellExtendTrait {
	def DataFormatter formatter = new DataFormatter()

	String getText() {
		def evaluator = sheet.workbook.getCreationHelper().createFormulaEvaluator()
		formatter.formatCellValue(this, evaluator)
	}
}