package net.poper.excelscript.extension

class PoiExt {
    /**
     * POIのオブジェクトにExcel編集に便利なメソッドを追加する
     */
    static init() {
        ExpandoMetaClass.enableGlobally()
        WorkbookExt.extend()
        SheetExt.extend()
        CellExt.extend()
    }
}