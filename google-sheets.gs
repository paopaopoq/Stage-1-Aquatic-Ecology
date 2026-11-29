function doPost(e) {
  try {
    var spreadsheet = SpreadsheetApp.openById("1Mx4Tg7auDbJONeB7PyEs-uh9Zimpx8FOmYJDy6jpGBg");
    var sheet = spreadsheet.getSheetById(0);
    if (!sheet) throw new Error("找不到 gid=0 的工作表");

    var raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var data = JSON.parse(raw);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "時間戳記", "關卡名稱", "探索者姓名", "學號組別",
        "測驗答對題數", "測驗分數", "作答紀錄(JSON)",
        "遊戲總積分", "最終水質", "攔截污染數"
      ]);
    }

    sheet.appendRow([
      data.timestamp || new Date().toLocaleString("zh-TW"),
      data.stage || "關卡一：覺軒花園的微型里海",
      data.learnerName || "匿名探索者",
      data.learnerId || "",
      data.quizAccuracy || "0 / 10 題",
      data.quizScore || 0,
      JSON.stringify(data.answers || {}),
      data.gameScore !== undefined ? data.gameScore : 0,
      data.waterQuality || "",
      data.junkBlocked !== undefined ? data.junkBlocked : 0
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error("Google Sheets 寫入失敗:", error);
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
