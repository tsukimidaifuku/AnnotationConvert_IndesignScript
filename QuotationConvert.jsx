#target "indesign"

(function () {

    if (app.documents.length === 0) {
        alert("ドキュメントを開いてからスクリプトを実行してください。");
        return;
    }

    var doc = app.activeDocument;

    // ==== 設定：文字スタイル名 ====
    var QUOTE_STYLE_NAME  = "等幅クォート";

    // ==== ヘルパー ====

    function getCharStyle(name) {
        var s = doc.characterStyles.itemByName(name);
        return s.isValid ? s : null;
    }

    function clearFindChangeGrep() {
        app.findGrepPreferences   = NothingEnum.nothing;
        app.changeGrepPreferences = NothingEnum.nothing;
    }

    // ==== “…” の前後・内側に四分アキを入れる ====
    // 例: “積雪” → ␣“␣積雪␣”␣
    function adjustDoubleQuotes() {
        var quarter = "\u2005"; // 四分アキ

        clearFindChangeGrep();

        // “ と ” の「内側の余白」を一度正規化してから、
        // ペア全体を ␣“␣$1␣”␣ に置き換える
        app.findGrepPreferences.findWhat =
            "“\\s*(.+?)\\s*”"; // 既存の空白（全角/四分など）も吸収

        app.changeGrepPreferences.changeTo =
            quarter + "“" + quarter + "$1" + quarter + "”" + quarter;

        var res = doc.changeGrep();
        var n   = res ? res.length : 0;

        clearFindChangeGrep();
        return n; // 何組処理したか
    }

    // ==== “ と ” に 等幅クォートスタイルを適用 ====
    function applyQuoteStyle(quoteStyle) {
        clearFindChangeGrep();

        // U+201C と U+201D の両方を対象
        app.findGrepPreferences.findWhat = "[\u201C\u201D]";
        app.changeGrepPreferences.appliedCharacterStyle = quoteStyle;

        var res = doc.changeGrep();
        var n   = res ? res.length : 0;

        clearFindChangeGrep();
        return n; // 何文字に適用したか
    }

    // ==== 文字スタイル取得 ====

    var quoteStyle  = getCharStyle(QUOTE_STYLE_NAME);

    if (!quoteStyle) {
        alert(
            "必要な文字スタイルが見つかりません。\r\r" +
            "次の文字スタイルを作成してください：\r" +
            "・" + QUOTE_STYLE_NAME + "\r"
        );
        return;
    }

    // ==== 件数カウンタ ====

    var counts = {
        quotesPairs : 0,
        quoteStyled : 0
    };

    // ==== メイン処理 ====

    function main() {
        // 1) “…” のアキ整形
        counts.quotesPairs = adjustDoubleQuotes();

        // 2) “ と ” に 等幅クォートスタイル適用
        counts.quoteStyled = applyQuoteStyle(quoteStyle);
    }

    app.doScript(
        main,
        ScriptLanguage.JAVASCRIPT,
        undefined,
        UndoModes.ENTIRE_SCRIPT,
        "等幅クォート整理"
    );

    // ==== 結果ポップアップ ====

    var msg =
        "変換が完了しました。（等幅クォート）\r\r" +
        "・等幅クォートスタイル適用組数:" + counts.quotesPairs + " 組\r";

    alert(msg);

})();
