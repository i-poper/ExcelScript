package net.poper.excelscript

import org.codehaus.groovy.control.CompilerConfiguration

class ExcelScript {
    def scriptFile
    
    static main(args) {
        args.each { println it }
        if( args.length < 1 ) {
            exit(1)
        }
        def excelScript = new ExcelScript()
        excelScript.scriptFile = args[0]
        excelScript.start()
    }
    
    void start() {
        def config = new CompilerConfiguration()
        config.scriptBaseClass = 'net.poper.excelscript.ExcelDslScript'
        def shell = new GroovyShell(this.class.classLoader, config)
        def script = shell.parse(new File(scriptFile))
        def result = script.run()
    }
}