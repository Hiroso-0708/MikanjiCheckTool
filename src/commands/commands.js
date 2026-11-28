/* global Office, Word, document */

Office.onReady(() => {
});

async function getSelectedText(event) {
  try {
    const selectedText = await Word.run(async (context) => {

      // 古いチェック対象の目印を取得
      const oldControls =
        context.document.contentControls.getByTag("MikanjiCheckerTarget");

      oldControls.load("items");
      await context.sync();

      // 古い目印を削除（本文の文字は残す）
      oldControls.items.forEach((control) => {
        control.delete(true);
      });

      await context.sync();

      // 今回選択している文章を取得
      const selection = context.document.getSelection();

      selection.load("text");
      await context.sync();

      const text = selection.text;

      // 新しいチェック対象の目印を付ける
      const contentControl = selection.insertContentControl();

      contentControl.tag = "MikanjiCheckerTarget";
      contentControl.appearance = "Hidden";

      await context.sync();

      return text;
    });

    document.getElementById("selected-text").textContent =
      selectedText || "文章を取得できませんでした。";

  } catch (error) {
    console.error("文章の取得に失敗:", error);

  } finally {
    event.completed();
  }
}

// 右クリックメニューと関数を紐づける
Office.actions.associate("getSelectedText", getSelectedText);