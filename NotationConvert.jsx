#target "indesign"

(function () {

    if (app.documents.length === 0) {
        alert("ドキュメントを開いてからスクリプトを実行してください。");
        return;
    }

    var doc = app.activeDocument;

    // ==== 設定：文字スタイル名 ====
    var KENTEN_STYLE_NAME = "圏点";
    var BOLD_STYLE_NAME   = "太字";
    var TCY_STYLE_NAME    = "縦中横";

    // ==== ヘルパー ====

    function getCharStyle(name) {
        var s = doc.characterStyles.itemByName(name);
        return s.isValid ? s : null;
    }

    function clearFindChangeGrep() {
        app.findGrepPreferences   = NothingEnum.nothing;
        app.changeGrepPreferences = NothingEnum.nothing;
    }

    // GREP 置換を実行して「何件置換したか（数値）」を返す
    function runGrep(findWhat, changeTo, charStyle) {
        clearFindChangeGrep();
        app.findGrepPreferences.findWhat = findWhat;

        if (changeTo !== null && changeTo !== undefined) {
            app.changeGrepPreferences.changeTo = changeTo;
        }
        if (charStyle) {
            app.changeGrepPreferences.appliedCharacterStyle = charStyle;
        }

        var res = doc.changeGrep();          // Array<Text>
        var n   = res ? res.length : 0;      // 必ず数値にする

        clearFindChangeGrep();
        return n;
    }

    // ==== 1) ｜…《…》 → 本物のグループルビ ====

    function convertRubyMarkup() {
        clearFindChangeGrep();
        app.findGrepPreferences.findWhat = "｜(.+?)《(?!＃)(.+?)》";
        var found = doc.findGrep();
        clearFindChangeGrep();

        // 後ろから処理：インデックスズレ防止
        for (var i = found.length - 1; i >= 0; i--) {
            var t    = found[i];
            var full = t.contents;       // 例: "｜吾輩《わがはい》"

            var m = /｜(.+?)《(?!＃)(.+?)》/.exec(full);
            if (!m) continue;

            var base = m[1];             // 吾輩
            var ruby = m[2];             // わがはい

            var story      = t.parentStory;
            var firstChar  = t.characters[0];
            var startIndex = firstChar.index;  // ストーリー内での開始位置

            // マーカーを本体文字だけに置き換え
            t.contents = base;

            // 置き換え後の範囲を取り直す
            var rubyChars = story.characters.itemByRange(
                startIndex,
                startIndex + base.length - 1
            );

            try {
                rubyChars.rubyFlag   = true;
                rubyChars.rubyType   = RubyTypes.GROUP_RUBY; // ★ RubyTypes（s 付き）
                rubyChars.rubyString = ruby;
            } catch (e) {
                // ここで止めたくない場合は握りつぶす
                // $.writeln("Ruby error: " + e.message);
            }
        }

        return found.length;  // 見つかった件数をそのまま返す
    }


    // ==== 文字スタイル取得 ====

    var kentenStyle = getCharStyle(KENTEN_STYLE_NAME);
    var boldStyle   = getCharStyle(BOLD_STYLE_NAME);
    var tcyStyle    = getCharStyle(TCY_STYLE_NAME);

    if (!kentenStyle || !boldStyle || !tcyStyle) {
        alert(
            "必要な文字スタイルが見つかりません。\r\r" +
            "次の 3 つの文字スタイルを作成してください：\r" +
            "・" + KENTEN_STYLE_NAME + "\r" +
            "・" + BOLD_STYLE_NAME   + "\r" +
            "・" + TCY_STYLE_NAME    + "\r"
        );
        return;
    }


    // ==== 件数カウンタ（外側で定義） ====

    var counts = {
        ruby         : 0,
        kentenTag    : 0,
        boldTag      : 0,
        tcyTag       : 0,
        bracketKenten: 0,
    };

    // ==== メイン処理（doScript で 1 アンドゥにまとめる） ====

    function main() {
        // 1) グループルビ
        counts.ruby = convertRubyMarkup();

        // 2) ｜…《＃圏点》 → 圏点
        counts.kentenTag = runGrep("｜(.+?)《＃圏点》", "$1", kentenStyle);

        // 3) ｜…《＃太字》 → 太字
        counts.boldTag = runGrep("｜(.+?)《＃太字》", "$1", boldStyle);

        // 4) ｜…《＃縦中横》 → 縦中横
        counts.tcyTag = runGrep("｜(.+?)《＃縦中横》", "$1", tcyStyle);

        // 5) 【…】 → 中身に圏点
        counts.bracketKenten = runGrep("【(.+?)】", "$1", kentenStyle);

    }

    app.doScript(
        main,
        ScriptLanguage.JAVASCRIPT,
        undefined,
        UndoModes.ENTIRE_SCRIPT,
        "記法→組版 自動変換"
    );

    // ==== 結果ポップアップ ====

    var msg =
        "変換が完了しました。\r\r" +
        "・グループルビ（｜…《…》）: " + counts.ruby          + " 件\r" +
        "・｜…《＃圏点》              : " + counts.kentenTag     + " 件\r" +
        "・｜…《＃太字》              : " + counts.boldTag       + " 件\r" +
        "・｜…《＃縦中横》            : " + counts.tcyTag        + " 件\r" +
        "・【…】 → 圏点               : " + counts.bracketKenten + " 件\r" ;

    alert(msg);

})();
