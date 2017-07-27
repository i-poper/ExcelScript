package net.poper.excelscript

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet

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
    public Iterator<Map<String, Cell>> iterator() {
        return new Iterator<Map<String,String>>() {
                    int index = rowIndex
                    boolean hasNext() {
                        index <= sheet.lastRowNum
                    }

                    Map<String, String> next() {
                        Row row = sheet.getRow( index++ )
                        headerMap.collectEntries { k, v ->
                            [(v):row.getCell(k)]
                        }
                    }
                }
    }

    @Override
    public int size() {
        return sheet.lastRowNum -  rowStartIndex
    }
}
