//Webアプリ画面の呼び出し
const doGet = (e) => {
  return HtmlService.createHtmlOutputFromFile("index");
};


//classを使い書き込むシートを作成する処理とデータの書き込み処理をまとめる
class SheetHelper {
  constructor(sheetName, res = null) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    this.sheet = ss.getSheetByName(sheetName);
    this.res = res; // 1. setup() で使えるように保持
    this.value = null;

    if (!this.sheet) {
      let lastHeader = null;
      if (sheetName === "通帳明細") {
        lastHeader = "現在の通帳明細";
      } else if (sheetName === "貯金明細") {
        lastHeader = "現在の貯金金額";
      } else {
        throw new Error(`未対応のシート名です: ${sheetName}`);
      }

      this.sheet = ss.insertSheet(sheetName);
      const template = ["日付", "金額", "収入合計", "使用額", lastHeader];
      this.sheet.getRange(1, 1, 1, template.length).setValues([template]);
      SpreadsheetApp.flush();
    } else {
      // 2. 既にシートがある場合は現在の残高（E2）を読み込む（データがある場合）
      if (this.sheet.getLastRow() >= 2) {
        this.value = this.sheet.getRange(2, 5).getValue();
      }
    }
  }

  setup() {
    const detect = this.sheet.getRange(2, 1).getValue();
    if(String(detect).trim() !== ''){
      throw new Error ("初期設定済みです!");
    }
    // 1行目は見出しなので、2行目に初期値を書き込む
    this.sheet.getRange(2, 1).setValue(new Date());
    this.sheet.getRange(2, 2).setValue(this.res); // 1. this.res を使用
    this.sheet.getRange(2, 3).setValue(`=SUM($B$2:$B)`);
    this.sheet.getRange(2, 5).setValue(`=SUM($B$2:$B)-SUM($D$2:$D)`);

    SpreadsheetApp.flush();
    // 3. 現在の残高（E2）を取得
    this.value = this.sheet.getRange(2, 5).getValue();
  }

  payWriter(date, res) {
    const nextRow = this.sheet.getLastRow() + 1;

    const writerList = [date, res] 

    this.sheet.getRange(nextRow, 1, 1, writerList.length).setValues([writerList]);

    SpreadsheetApp.flush();
    //現在の残高（E2）を取得
    this.value = this.sheet.getRange(2, 5).getValue();
  }

  payExpenditure(date, res){
    const nextRow = this.sheet.getLastRow() + 1;

    this.sheet.getRange(nextRow, 1).setValue(date);

    this.sheet.getRange(nextRow, 4).setValue(res);

    SpreadsheetApp.flush();
    //現在の残高（E2）を取得
    this.value = this.sheet.getRange(2, 5).getValue();
  }
}


// Webアプリ画面起動時の明細読み込み処理
const startLoad = () => {
  const payslip = new SheetHelper("通帳明細");
  const saving = new SheetHelper("貯金明細");

  return {
    payslip: payslip.value,
    saving: saving.value
  };
};


// 初期設定用の処理
const setup = (payslipVal, savingVal) => {
  const payslip = new SheetHelper("通帳明細", payslipVal);
  const saving = new SheetHelper("貯金明細", savingVal);

  payslip.setup();
  saving.setup();

  return {
    firstPayslip: payslip.value,
    firstSaving: saving.value
  };
};


//給料書き込みの処理
const writerPayslip = (paydayValVal, payslipVal) => {
  const payslip = new SheetHelper("通帳明細");

  payslip.payWriter(paydayValVal, payslipVal);

  return payslip.value;

}


//支出書き込みの処理
const writerpayExpenditure = (paymentDateVal, paymentVal) => {
  const payslip = new SheetHelper("通帳明細");

  payslip.payExpenditure(paymentDateVal, paymentVal);

  return payslip.value;

}


//貯金収支
const writerSaving = (savingDayVal, savingVal, savingSelectVal) => {
  const saving = new SheetHelper("貯金明細");

  if (savingSelectVal === "in"){
    saving.payWriter(savingDayVal, savingVal);
  } else {
    saving.payExpenditure(savingDayVal, savingVal);
  }

  return saving.value;
}
