package net.poper.poi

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
import org.apache.poi.ss.usermodel.WorkbookFactory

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

    /**
     * ワークブックをファイルへ出力
     */
    static _write( workbook, filename ) {
        new File(filename).withOutputStream { stream ->
            workbook.write( stream )
        }
    }

    static extend() {
        Workbook.metaClass {
            'static' {
                createXlsx { new XSSFWorkbook() as Workbook }
                createXls { new HSSFWorkbook() as Workbook }
                load = { String filename, String passwd=null ->
                    new File(filename).withInputStream { WorkbookFactory.create( it, passwd ) }
                }
                loadLW = { String filename, readOnly=false, String passwd=null ->
                    WorkbookFactory.create( new File(filename), passwd, readOnly )
                }
            }

            /**
             * ファイルへの出力
             */
            write { String filename -> _write( delegate, filename ) }
                        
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