/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, Word */

// jsonをkanjiDataとして読み込む
import kanjiData from "./kanji_data.json"

// 選択された学年の初期値
let targetGrade = null;

// Wordの起動を待つ
Office.onReady((info) => {
  if (info.host === Office.HostType.Word) {
    //HTMLから指定したIDの要素を取得
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = run;
    document.getElementById("grade-button").addEventListener("click", showGradeSelect);
    document.querySelectorAll(".grade-option").forEach((button) => {
    button.addEventListener("click", () => {
        targetGrade = Number(button.dataset.grade);

        document.getElementById("grade-button").textContent =
            button.textContent + " ▼";

        document.getElementById("grade-area").style.display = "none";
      });
  });
    document.getElementById("target-grade").addEventListener("change", () => {
      const gradeArea = document.getElementId("grade-area");
      gradeArea.style.display = "none";
    });
  }
});

// 学年選択関数
function showGradeSelect() {
    const gradeArea = document.getElementById("grade-area");

    gradeArea.style.display =
      gradeArea.style.display === "none" ? "block" : "none";
}

// Wordに対して処理を実行する
export async function run() {
  return Word.run(async (context) => {
    // Wordで選択されている範囲を取得する
    const selection = context.document.getSelection();
    

    // 選択範囲の文字列を読み込む
    selection.load("text");

    // Wordとの通信を実行
    await context.sync();

    // 取得した文書をHTMLに表示
    const output = document.getElementById("selected-text");
    const kanjiOutput = document.getElementById("kanji-result");
    if(selection.text.trim() === "") {
      output.textContent = "文章が表示されていません。";
      kanjiOutput.textContent = "文章が選択されていません。"
      return;
    }else{
      output.textContent = selection.text;
    }

    // 選択した文章から漢字を抽出する
    const kanjiList = selection.text.match(/\p{Script=Han}/gu) ?? [];

    // 重複する漢字を取り除く
    const uniqueKanji = [...new Set(kanjiList)];

    // 未習漢字を判定する
    const unlearnedKanji = uniqueKanji.filter((kanji) => {
      const data = kanjiData[kanji];

      return data && data.grade > targetGrade;
    });

    const markedText = [...selection.text].map((char) => {
      if (unlearnedKanji.includes(char)) {
        return `<span class="unlearned">${char}</span>`;
      }

      return char;
    }).join("");
    
    console.log(markedText);
    kanjiOutput.innerHTML = markedText;
  });
}
