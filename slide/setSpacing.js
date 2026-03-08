/**
 * スライド内の全テキストボックス・表に対し、行間と「箇条書き時の段落下の余白」を一括設定します。
 */
function setSpacingForAllSlides() {
  const LINE_SPACING = 1.2;

  const presentation = SlidesApp.getActivePresentation();
  const slides = presentation.getSlides();

  slides.forEach((slide, index) => {
    slide.getPageElements().forEach(element => {
      const type = element.getPageElementType();

      // 1. シェイプ（テキストボックス含む）の処理
      if (type === SlidesApp.PageElementType.SHAPE) {
        const shape = element.asShape();
        processTextRange(shape.getText(), index);
      }
      // 2. 表（テーブル）の処理
      else if (type === SlidesApp.PageElementType.TABLE) {
        const table = element.asTable();
        for (let r = 0; r < table.getNumRows(); r++) {
          for (let c = 0; c < table.getNumColumns(); c++) {
            processTextRange(table.getCell(r, c).getText(), index);
          }
        }
      }
    });
  });

  // --- テキストの段落ごとに行間と余白を適用する関数 ---
  function processTextRange(textRange, slideIndex) {
    // テキストが存在し、空でない場合のみ処理
    if (textRange && textRange.asString().trim().length > 0) {
      try {
        const paragraphs = textRange.getParagraphs();

        paragraphs.forEach(para => {
          const range = para.getRange();
          const style = range.getParagraphStyle();

          // 全体の行間を設定（100を基準としたパーセンテージ）
          style.setLineSpacing(LINE_SPACING * 100);
        });
      } catch (e) {
        console.warn(`スライド ${slideIndex + 1} の要素でスキップしました: ${e.message}`);
      }
    }
  }
}


/**
 * 現在選択しているスライド内の全テキストに対し、
 * 行間と箇条書きの段落下余白を一括設定します。
 */
function setSpacingForActiveSlides() {
  const LINE_SPACING = 1.2;

  const presentation = SlidesApp.getActivePresentation();
  const selection = presentation.getSelection();

  if (!selection) {
    SlidesApp.getUi().alert("エラー", "スライドを開いた状態で実行してください。", SlidesApp.getUi().ButtonSet.OK);
    return;
  }

  let targetSlides = [];

  // 1. 左側のサムネイルでスライド（複数可）を選択している場合
  if (selection.getSelectionType() === SlidesApp.SelectionType.PAGE) {
    targetSlides = selection.getPageRange().getPages();
  }
  // 2. スライド内の要素を選択している、または編集中などの場合（現在の1枚を取得）
  else {
    const currentPage = selection.getCurrentPage();
    if (currentPage) {
      targetSlides.push(currentPage);
    }
  }

  if (targetSlides.length === 0) {
    SlidesApp.getUi().alert("エラー", "対象のスライドを取得できませんでした。", SlidesApp.getUi().ButtonSet.OK);
    return;
  }

  let processedSlidesCount = 0;

  // 取得した対象スライドごとに処理を実行
  targetSlides.forEach(slide => {
    slide.getPageElements().forEach(element => {
      const type = element.getPageElementType();

      // シェイプ（テキストボックス）の処理
      if (type === SlidesApp.PageElementType.SHAPE) {
        processTextRange(element.asShape().getText());
      }
      // 表（テーブル）の処理
      else if (type === SlidesApp.PageElementType.TABLE) {
        const table = element.asTable();
        for (let r = 0; r < table.getNumRows(); r++) {
          for (let c = 0; c < table.getNumColumns(); c++) {
            processTextRange(table.getCell(r, c).getText());
          }
        }
      }
    });
    processedSlidesCount++;
  });

  // --- テキストの段落ごとに行間と余白を適用する内部関数 ---
  function processTextRange(textRange) {
    if (textRange && textRange.asString().trim().length > 0) {
      try {
        const paragraphs = textRange.getParagraphs();

        paragraphs.forEach(para => {
          const range = para.getRange();
          const style = range.getParagraphStyle();

          // 行間を設定
          style.setLineSpacing(LINE_SPACING * 100);
        });
      } catch (e) {
        console.warn(`要素の処理をスキップしました: ${e.message}`);
      }
    }
  }

}
