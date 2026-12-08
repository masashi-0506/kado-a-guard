/**
 * A列の見張り v1.0.0：編集された行の自動ステータスの式と見出しを戻します。
 * 外し方：このファイルを消す。予約は無い。
 */
function onEdit(e) {
  try {
    KAG_onEdit_(e);
  } catch (KAG_error) {
    // セルの値やエラー本文を含めず、既知のエラー名だけを記録します。
    var KAG_name = KAG_error && KAG_error.name;
    var KAG_safeName = /^(Error|TypeError|RangeError|ReferenceError|SyntaxError|URIError|EvalError)$/.test(KAG_name)
      ? KAG_name : 'Error';
    console.error('A列の見張りで止まりました', KAG_safeName);
  }
}

function KAG_onEdit_(KAG_event) {
  if (!KAG_event || !KAG_event.range) return;
  var KAG_range = KAG_event.range;
  var KAG_sheet = KAG_range.getSheet();
  if (KAG_sheet.getSheetId() !== 1595668154) return;

  var KAG_firstRow = KAG_range.getRow();
  var KAG_lastRow = KAG_range.getLastRow();
  if (KAG_lastRow < 3) return;
  var KAG_includesA = KAG_range.getColumn() === 1;
  var KAG_start = Math.max(4, KAG_firstRow);
  var KAG_end = Math.min(KAG_lastRow, KAG_sheet.getMaxRows());
  var KAG_repaired = false;

  if (KAG_start <= KAG_end) {
    // 編集された行のA列だけを一度で読み、違いがあれば一度で戻します。
    var KAG_target = KAG_sheet.getRange(KAG_start, 1, KAG_end - KAG_start + 1, 1);
    var KAG_actual = KAG_target.getFormulas();
    var KAG_expected = [];
    var KAG_differs = false;
    for (var KAG_row = KAG_start; KAG_row <= KAG_end; KAG_row++) {
      var KAG_formula = KAG_formula_(KAG_row);
      KAG_expected.push([KAG_formula]);
      if (KAG_actual[KAG_row - KAG_start][0] !== KAG_formula) KAG_differs = true;
    }
    if (KAG_differs) {
      KAG_target.setFormulas(KAG_expected);
      KAG_repaired = true;
    }
  }

  if (KAG_includesA && KAG_firstRow <= 3 && KAG_lastRow >= 3) {
    var KAG_header = KAG_sheet.getRange(3, 1);
    if (KAG_header.getValue() !== '自動\nステータス') {
      KAG_header.setValue('自動\nステータス');
      KAG_repaired = true;
    }
  }
  if (KAG_includesA && KAG_repaired) {
    KAG_event.source.toast('A列「自動ステータス」は式で自動で出ます。入力された内容は元に戻しました。', 'A列は入力できません', 6);
  }
}

function KAG_formula_(KAG_row) {
  return '=IF($D' + KAG_row + '="","",IF(AND(ISNUMBER($N' + KAG_row + '),$N' + KAG_row + '<EOMONTH(TODAY(),-1)+1),"退職済",IF(AND(ISNUMBER($N' + KAG_row + '),$N' + KAG_row + '<EOMONTH(TODAY(),0)+1),"当月退職",IF($I' + KAG_row + '<>"",IF($I' + KAG_row + '<=TODAY(),"稼働中","稼働予定"),IF($H' + KAG_row + '<>"","稼働予定",IF($G' + KAG_row + '<>"","決定済",""))))))';
}
