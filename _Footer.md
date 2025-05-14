安全のためVBAなどのマクロは不使用。
.xlsxm ではなく.xlsx で動かすことができるエクセルの簡易マクロ機能「オフィススクリプト（2023年搭載）」使用。

function main(workbook: ExcelScript.Workbook) {
	let selectedSheet = workbook.getActiveWorksheet();
	selectedSheet.getRange("F1").copyFrom(selectedSheet.getRange("F5"), ExcelScript.RangeCopyType.values, false, false);
}

F5をコピーしてF1へ値のみペーストするスクリプト。
同様のボタンがもう1個あります。それだけです。






