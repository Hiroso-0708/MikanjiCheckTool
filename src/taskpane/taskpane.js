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
  const output = document.getElementById("selected-text");
  const kanjiOutput = document.getElementById("kanji-result");

  const text = output.innerText;

  if (text.trim() === "") {
    kanjiOutput.textContent = "文章を入力してください。";
    return;
  }

  const markedText = [...text].map((char) => {
    const escapedChar = char
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");

    // 漢字以外はそのまま表示
    if (!/\p{Script=Han}/u.test(char)) {
      return escapedChar;
    }

    const data = kanjiData[char];

    // 学年未選択、またはJSONに登録されていない漢字
    if (targetGrade === null || !data) {
      return `<span class="unlearned">${escapedChar}</span>`;
    }

    // 選択した学年より上で習う漢字
    if (Number(data.grade) > targetGrade) {
      return `<span class="unlearned">${escapedChar}</span>`;
    }

    // 選択した学年までに習う漢字
    return escapedChar;
  }).join("");

  kanjiOutput.innerHTML = markedText;
}