package net.poper.excelscript

import org.codehaus.groovy.control.CompilerConfiguration
import org.codehaus.groovy.control.customizers.ImportCustomizer

import net.poper.excelscript.extension.CellExt
import net.poper.excelscript.extension.SheetExt
import net.poper.excelscript.extension.WorkbookExt

class ExcelScript {
    def scriptFile
    def args
    
    static main(args) {
        if( args.length < 1 ) {
            println "usage: excelscript <script> <args ...>"
            System.exit(1)
        }
        def excelScript = new ExcelScript()
        excelScript.scriptFile = args[0]
        excelScript.args = args
        excelScript.start()
    }
    
    void start() {
        poiExtension()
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

        // スクリプトファイルのフォルダをクラスパスに追加する
        def classPath = config.classpath
        def scriptFileObj = new File(scriptFile)
        config.classpathList = classPath + [scriptFileObj.parent?:"."]

        def shell = new GroovyShell(this.class.classLoader, binding, config)
        def script = shell.parse(scriptFileObj)
        def result = script.run()
    }
        
    /**
     * POIのオブジェクトにExcel編集に便利なメソッドを追加する
     */
    void poiExtension() {
        ExpandoMetaClass.enableGlobally()
        WorkbookExt.extend()
        SheetExt.extend()
        CellExt.extend()
    }
}