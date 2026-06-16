ExcelScript
===========

## 概要

Excel ファイルの中から情報を引き出し、加工して Excel ファイルに出力したり、 CSV に出力したりすることが出来る `groovy` の文法を使ったスクリプト。  
簡潔に処理できるように様々な関数を用意する。

## 目的

既存の複数のExcelファイルを、あるキーでjoinして別のファイルへ出力するなど、DB的な使い方をしたいことがある。DBでも良いが、編集のしやすさ、見やすさからExcelを使いたい事は多いと思う。  
こうして作られたExcelファイルに対し、加工を簡単に行える様にしたい。

## 設定

アーカイブを適当なディレクトリに展開し、展開してできたディレクトリ `bin` に `PATH` を通す。

## 使い方

### スクリプトを書いてみる

良くある `Hello, world!`的なサンプルを書いてみる。何も書かれていないExcelファイルを`sample.xlsx`として用意しておく。以下、同じディレクトリで作業する。

```
def wb = loadExcel( "sample.xlsx" )   // (1)
wb[0].A1.value = "Hello, world!"      // (2)
wb.write( "sample2.xlsx" )            // (3)
```
`copy.ges`として保存する。  
以下のコマンドを実行する。

```
excelscript copy.ges
```

`sample2.xlsx` が作成されており、開くと`A1`のセルに`Hello, world!`が記入されている。
不要かもしれないが、スクリプトの解説をすると、

(1) 変数`wb`に`sample.xlsx`を読み込んだ`Workbook`を設定  
(2) セル`A1`に`Hello, world!`を設定する  
(3) 編集した内容を`sample2.xlsx`へ書き出す  

のようになる。

### 起動

コマンドの書式は以下。excelscriptへのパスが通っている前提。

``` shell
excelscript <スクリプト名> [<引数> ...]
```

スクリプト名はパスを含める。

引数は、スクリプト内で配列 `args` として参照できる。  
`args[0]` はスクリプトのフルパスが設定されており、`args[1]` 以降に `<引数> ...` が設定される。

## License

This project is licensed under the Apache License, Version 2.0.
See [LICENSE](LICENSE) for details.

本プロジェクトは Apache License, Version 2.0 の下で公開されています。
詳細は [LICENSE](LICENSE) を参照してください。

## Disclaimer

This project is independently developed by the author.
It is not affiliated with or endorsed by any employer, client, or organization.
The software is provided as-is, without warranty.

本プロジェクトは作者個人によって開発されたものです。
特定の勤務先、取引先、顧客、その他の組織を代表するものではありません。
本ソフトウェアは現状有姿で提供され、動作保証はありません。
