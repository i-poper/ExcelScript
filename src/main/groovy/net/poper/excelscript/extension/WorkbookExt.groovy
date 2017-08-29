package net.poper.excelscript.extension

import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.hssf.usermodel.HSSFWorkbook
import org.apache.poi.xssf.usermodel.XSSFWorkbook

class WorkbookExt {
    static extend() {
        Workbook.metaClass {
            'static' {
                createXlsx { new XSSFWorkbook() as Workbook }
                createXls { new HSSFWorkbook() as Workbook }
            }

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