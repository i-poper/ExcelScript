package net.poper.excelscript

import spock.lang.Specification
import spock.lang.Unroll

class ExcelScriptTest extends Specification {
    @Unroll
    def "external #type"(type, expect, script) {
    setup:
        def ges = new ExcelScript()
        ges.scriptFile = script
        ges.args = [ (ges.scriptFile) ]
        def result
        try {
            ges.start()
            result = true
        }
        catch (Exception e ) {
            e.printStackTrace()
            result = false
        }

    expect:
        result == expect
        
    where:
        type         | expect | script
        "module"     | true   | "test/script/script-1/script.ges"
        "lib/module" | true   | "test/script/script-2/script.ges"
        "lib/jar"    | true   | "test/script/script-3/script.ges"
        "module NG"  | false  | "test/script/script-4/script.ges"
    }
}