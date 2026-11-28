
/* global Office, Word */

Office.onReady(() => {
});

// Wordで選択した文章を取得する
async function getSelectedText(event) {
  const output = document.getElementById("selected-text");

  try {
    // 処理が呼び出されたか確認する
    if (output) {
      output.textContent = "右クリックメニューが実行されました。文章を取得中...";
    }

    // Wordから選択範囲を取得する
    const selectedText = await Word.run(async (context) => {
      const selection = context.document.getSelection();

      selection.load("text");
      await context.sync();

      return selection.text;
    });

    // 作業ウィンドウに文章を表示する
    if (output) {
      output.textContent = selectedText || "選択した文章が取得できませんでした。";
    }

  } catch (error) {
    console.error("文章の取得に失敗しました:", error);

    if (output) {
      output.textContent = "エラー：" + error.message;
    }

  } finally {
    event.completed();
  }
}

Office.actions.associate("getSelectedText", getSelectedText);
