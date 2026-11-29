function doPost(e) {
  try {
    var spreadsheet = SpreadsheetApp.openById("1Mx4Tg7auDbJONeB7PyEs-uh9Zimpx8FOmYJDy6jpGBg");
    var sheet = spreadsheet.getSheetById(0);
    if (!sheet) throw new Error("找不到 gid=0 的工作表");

    var raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    var data = JSON.parse(raw);
    var answerHeaders = [];
    for (var i = 1; i <= 10; i += 1) {
      answerHeaders.push("第" + i + "題作答");
    }

    var headers = [
      "時間戳記", "關卡名稱", "探索者姓名", "學號組別",
      "測驗答對題數", "測驗分數", "作答紀錄(JSON)",
      "遊戲總積分", "最終水質", "攔截污染數",
      "測驗是否通過"
    ].concat(answerHeaders, [
      "剩餘秒數", "吃到天然食物數", "吃到污染物數",
      "最高連擊", "遊戲狀態"
    ]);

    var lastRow = sheet.getLastRow();
    var lastColumn = sheet.getLastColumn();
    var finalHeaders = lastRow === 0
      ? []
      : sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    headers.forEach(function (header) {
      if (finalHeaders.indexOf(header) === -1) finalHeaders.push(header);
    });

    if (lastRow === 0) {
      sheet.appendRow(finalHeaders);
    } else {
      sheet.getRange(1, 1, 1, finalHeaders.length).setValues([finalHeaders]);
    }

    var answers = data.answers || {};
    var answerCells = [];
    for (var questionId = 1; questionId <= 10; questionId += 1) {
      var answer = answers[questionId] || {};
      var selectedOptionId = answer.selectedOptionId || answer.selected || "";
      var selectedAnswer = answer.selectedAnswer || "";
      var correctOptionId = answer.correctOptionId || answer.correct || "";
      var correctAnswer = answer.correctAnswer || "";
      var cellText = selectedOptionId
        ? selectedOptionId + (selectedAnswer ? ". " + selectedAnswer : "")
        : "";

      if (answer.isCorrect === true) {
        cellText += "（答對）";
      } else if (correctOptionId) {
        cellText += "（正解：" + correctOptionId
          + (correctAnswer ? ". " + correctAnswer : "") + "）";
      }
      answerCells.push(cellText);
    }

    var learnerName = data.learnerName || "匿名探索者";
    var learnerId = data.learnerId || "";
    if (/^[=+\-@]/.test(learnerName)) learnerName = "'" + learnerName;
    if (/^[=+\-@]/.test(learnerId)) learnerId = "'" + learnerId;

    var valuesByHeader = {
      "時間戳記": data.timestamp || new Date().toLocaleString("zh-TW"),
      "關卡名稱": data.stage || "關卡一：覺軒花園的微型里海",
      "探索者姓名": learnerName,
      "學號組別": learnerId,
      "測驗答對題數": data.quizAccuracy || "0 / 10 題",
      "測驗分數": data.quizScore !== undefined ? data.quizScore : 0,
      "作答紀錄(JSON)": JSON.stringify(answers),
      "遊戲總積分": data.gameScore !== undefined ? data.gameScore : 0,
      "最終水質": data.waterQuality || "",
      "攔截污染數": data.junkBlocked !== undefined ? data.junkBlocked : 0,
      "測驗是否通過": data.quizPassed === true ? "是" : "否",
      "剩餘秒數": data.timeLeft !== undefined ? data.timeLeft : "",
      "吃到天然食物數": data.naturalEaten !== undefined ? data.naturalEaten : 0,
      "吃到污染物數": data.junkEaten !== undefined ? data.junkEaten : 0,
      "最高連擊": data.maxCombo !== undefined ? data.maxCombo : 0,
      "遊戲狀態": data.gameStatus || ""
    };
    answerCells.forEach(function (cellText, index) {
      valuesByHeader["第" + (index + 1) + "題作答"] = cellText;
    });
    var row = finalHeaders.map(function (header) {
      return Object.prototype.hasOwnProperty.call(valuesByHeader, header)
        ? valuesByHeader[header]
        : "";
    });

    sheet.appendRow(row);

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
