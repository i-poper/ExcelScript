package net.poper.excelscript.extension

import org.apache.poi.hssf.usermodel.HSSFEvaluationWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.xssf.usermodel.XSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaParsingWorkbook;
import org.apache.poi.ss.formula.FormulaRenderer;
import org.apache.poi.ss.formula.FormulaRenderingWorkbook;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.Workbook

class WorkbookExt {
    static getWorkbookForFormula(workbook) {
        if( workbook instanceof HSSFWorkbook ) {
            return HSSFEvaluationWorkbook.create( (HSSFWorkbook)workbook )
        }
        else if( workbook instanceof XSSFWorkbook ) {
            return  XSSFEvaluationWorkbook.create( (XSSFWorkbook)workbook )
        }
        else {
            throw new UnsupportedOperationException( workbook.getClass().getName() )
        }
    }
    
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

            /**
             * 数式のパーサーを返す
             */
            getFormulaParser { ->
                FormulaParsingWorkbook wb = getWorkbookForFormula( delegate )
                return { formula -> FormulaParser.parse(formula, wb, FormulaType.CELL, -1) }
            }

            /**
             * 数式のレンダラーを返す
             */
            getFormulaRenderer { ->
                FormulaRenderingWorkbook wb = getWorkbookForFormula( delegate )
                return { ptgs -> FormulaRenderer.toFormulaString(book, ptgs) }
            }
        }
    }
}