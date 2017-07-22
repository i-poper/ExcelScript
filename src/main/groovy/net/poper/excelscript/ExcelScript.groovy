package net.poper.excelscript

import org.apache.poi.ss.usermodel.Cell
import org.apache.poi.ss.usermodel.DataFormatter
import org.apache.poi.ss.usermodel.Row
import org.apache.poi.ss.usermodel.Sheet
import org.apache.poi.ss.usermodel.Workbook
import org.codehaus.groovy.control.CompilerConfiguration

import groovy.text.SimpleTemplateEngine

class ExcelScript {
    def scriptFile
    
    static main(args) {
        args.each { println it }
        if( args.length < 1 ) {
            System.exit(status:1)
        }
        def excelScript = new ExcelScript()
        excelScript.scriptFile = args[0]
        excelScript.start()
    }
    
    void start() {
		poiExtention()
        def config = new CompilerConfiguration(sourceEncoding:'UTF-8')
        config.scriptBaseClass = 'net.poper.excelscript.ExcelDslScript'
        def shell = new GroovyShell(this.class.classLoader, config)
        def script = shell.parse(new File(scriptFile))
        def result = script.run()
    }
	
	/**
	 * POIのオブジェクトにExcel編集に便利なメソッドを追加する
	 */
	void poiExtention() {
		workbookExtention()
		sheetExtention()
		cellExtention()
	}
	
	/**
	 * Workbook に便利メソッドを追加
	 */
	void workbookExtention() {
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
		}
	}
	
	/**
	 * Sheet に便利メソッドを追加
	 */
	void sheetExtention() {	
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
			
			applyTemplate { binding ->
				delegate.each { Row row ->
					row.each { Cell cell ->
						replaceCell( cell, binding )
					}
				}
			}
			templateEngine = new SimpleTemplateEngine()
			
			replaceCell { Cell cell, Map binding ->
				String text = cell.text
				def result = templateEngine.createTemplate(text).make(binding)
				cell.cellValue = result.toString()
			}
		}
	}
	
	/**
	 * Cell に便利メソッドを追加
	 */
	void cellExtention() {	
		Cell.metaClass {
			formatter = new DataFormatter()
			
			getText {
				def evaluator = sheet.workbook.getCreationHelper().createFormulaEvaluator()
				formatter.formatCellValue(delegate, evaluator)
			}
		}
	}
}