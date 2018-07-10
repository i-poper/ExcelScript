package net.poper.excelscript

import groovy.io.FileType

import org.codehaus.groovy.control.CompilerConfiguration
import org.codehaus.groovy.control.customizers.ImportCustomizer

import net.poper.poi.CellExt
import net.poper.poi.PoiExt
import net.poper.poi.SheetExt
import net.poper.poi.WorkbookExt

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
        PoiExt.init()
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

        // スクリプトファイルのフォルダとそのlib配下とそのlib配下のjarをクラスパスに追加する
        def classPath = config.classpath
        def scriptFileObj = new File(scriptFile)
        def scriptParent = scriptFileObj.parent?:"."
        classPath += scriptParent
        def libObj = new File( scriptParent + File.separator + "lib" )
        if( libObj.exists() && libObj.isDirectory() ) {
            classPath += libObj.canonicalPath
            libObj.eachFileMatch( FileType.FILES, ~/.*\.(jar|zip)/ ) { classPath += it.canonicalPath }
        }
        config.classpathList = classPath

        def shell = new GroovyShell(this.class.classLoader, binding, config)
        def script = shell.parse(scriptFileObj)
        def result = script.run()
    }
}