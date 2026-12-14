# excel_addin_additional_functions
Excelの独自マクロの定義し、リボン部分に機能を登録し簡単に呼び出せるようにするアドインファイル。

## 導入
1. 「追加機能.xlam」を「%appdata%\Microsoft\AddIns\」に移動。<br>

1. Excelを開き、開発タブ > アドイン > Excelアドインをクリック。<br>
アドイン名である「追加機能」が表示されているのでチェックを入れる。<br>
[1.png](readme_images/1.png)<br>

1. ヘルプタブの右側に追加機能タブが表示される。<br>
(表示されない場合はExcelを再起動する。)<br>
[2.png](readme_images/2.png)<br>

## 機能追加、更新、削除
1. 任意の標準モジュールに、PrivateではないSubを定義。<br>
重要：引数には```control As IRibbonControl```を指定する。<br>
[3.png](readme_images/3.png)<br>

1. 「customUI14.xml」にリボンの構造を記載。<br>
```<tab>```を起点に```<group> > <button>```の構造になっている。<br>
```<group>, <button>```は複数配置が可能。<br>
onActionに1.で定義したSub名を記載。<br>
[4.png](readme_images/4.png)<br>
[5.png](readme_images/5.png)<br>

1. 一旦Excelを終了し、追加機能.xlamファイルの拡張子を.xlamから.zipに変更。<br>
ダブルクリックで解凍せずに開き、先ほど更新した「customUI14.xml」をドラッグアンドドロップ。<br>
「コピーして置き換える」を選択し、置き換え。<br>
[6.png](readme_images/6.png)<br>

1. 拡張子を.zipから.xlamに戻しExcelを起動。<br>
リボンに機能が変更されたか確認する。<br>
