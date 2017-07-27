package net.poper.excelscript

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.CellType
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.DateUtil
import org.apache.poi.ss.usermodel.FillPatternType
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import org.apache.poi.ss.util.CellUtil
import org.apache.poi.ss.util.SheetUtil
import org.codehaus.groovy.control.CompilerConfiguration
import org.codehaus.groovy.control.customizers.ImportCustomizer

import groovy.text.SimpleTemplateEngine

class ExcelScript {
    def scriptFile
    def args
    
    static main(args) {
        if( args.length < 1 ) {
            System.exit(status:1)
        }
        def excelScript = new ExcelScript()
        excelScript.scriptFile = args[0]
        excelScript.args = args
        excelScript.start()
    }
    
    void start() {
        poiExtention()
        Binding binding = new Binding()
        binding.setVariable("args", args) // 起動引数をスクリプトから参照できるようにする

        // デフォルトの import として設定する
        def importCustomizer = new ImportCustomizer()
        importCustomizer.addImport 'Colors', 'org.apache.poi.ss.usermodel.IndexedColors'
        ['Workbook', 'Sheet', 'Cell'].each {
            importCustomizer.addImports "org.apache.poi.ss.usermodel.$it"
        }

        CompilerConfiguration config = new CompilerConfiguration(sourceEncoding:'UTF-8')
        config.scriptBaseClass = 'net.poper.excelscript.ExcelDslScript'
        config.addCompilationCustomizers(importCustomizer)

        def shell = new GroovyShell(this.class.classLoader, binding, config)
        def script = shell.parse(new File(scriptFile))
        def result = script.run()
    }
        
    /**
     * POIのオブジェクトにExcel編集に便利なメソッドを追加する
     */
    void poiExtention() {
        workbookExtension()
        sheetExtension()
        cellExtension()
    }
        
    /**
     * Workbook に便利メソッドを追加
     */
    void workbookExtension() {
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
        }
    }
        
    /**
     * Sheet に便利メソッドを追加
     */
    void sheetExtension() { 
        Sheet.metaClass {
            /**
             * 指定したカラムが揃う行のデータを取得する
             * @param cols カラム名
             * @return レコードがMapになったList。見つからなかったらnull
             */
            getList { List<String> cols ->
                // ヘッダーを検索
                def headers = delegate.findResult { Row row ->
                    // ヘッダとして指定された文字が含まれている行を探す
                    def columns = row.findAll { Cell cell ->
                        cell.text in cols
                    }
                    // 重複を削除
                    columns.unique(true) { Cell a,b -> a.text <=> b.text }
                    // 重複を削除した上でヘッダの数が揃ったら、その行が探していた行
                    if( cols.size == columns.size ) columns
                }
                if( !headers ) return null // 見つからなかったらnull
                // カラム名と値を Entry とするマップを生成
                def colmap = headers.collectEntries { [(it.columnIndex):(it.text)] }
                new ExcelDataCollection(delegate, headers[0].row.rowNum + 1, colmap)
            }

            /**
             */       
            applyTemplate { Map binding ->
                delegate.each { Row row ->
                    row.each { Cell cell ->
                        replaceCell( cell, binding )
                    }
                }
            }
                        
            replaceCell { Cell cell, Map binding ->
                if( cell.getCellTypeEnum() == CellType.STRING ) {
                    def matcher = (cell.text =~ /^\$\{(.+)\}$/)
                    if( matcher.find() ) {
                        def value = binding[matcher[0][1]]
                        if( value ) {
                            cell.cellValue = value
                        }
                    }
                }
            }
            
            getCell { int x, int y ->
                SheetUtil.getCell( delegate, y, x )
            }
        }
    }
        
    /**
     * Cell に便利メソッドを追加
     */
    void cellExtension() {  
        Cell.metaClass {
            formatter = new DataFormatter()
                        
            getText {
                def evaluator = sheet.workbook.getCreationHelper().createFormulaEvaluator()
                formatter.formatCellValue(delegate, evaluator)
            }
            
            getDate { delegate.getDateCellValue() }
            
            getNum { delegate.getNumericCellValue() }
            
            getFormula { delegate.getCellFormula() }

            setBgColor { c ->
                CellUtil.setCellStyleProperty(delegate, CellUtil.FILL_FOREGROUND_COLOR, c.index)
                CellUtil.setCellStyleProperty(delegate, CellUtil.FILL_PATTERN, FillPatternType.SOLID_FOREGROUND)
            }
        }
    }
}