package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Workbook

class WorkbookExt {
    static extend() {
        Workbook.metaClass {
            write { String filename ->
                def o = new FileOutputStream(filename)
                try {
                    delegate.write(o)
                }
                finally {
                    try {
                        o.close()
                    }
                    catch (IOException e) {
                        // 二重のエラーは無視
                    }
                }
            }
                        
            /**
             * アクティブなSheetを取得
             */
            getSheet { ->
                delegate.getSheetAt(delegate.getActiveSheetIndex())
            }
                        
            /**
             * インデックスを指定して Sheet を取得
             */
            get { int index -> delegate.getSheetAt(index) }

            /**
             * 名前で Sheet を取得
             */
            get { String name -> delegate.getSheet( name ) }
            
            /**
             * Workbookのすべての数式を再計算
             */
            updateFormula { ->
                delegate.getCreationHelper().createFormulaEvaluator().evaluateAll()
            }
        }
    }
}