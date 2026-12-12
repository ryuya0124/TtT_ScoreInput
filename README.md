# TtT_ScoreInput

テトテコネクトのプレイ記録をCSVから読み込み、Excelのクリアシートに反映する非公式デスクトップアプリです。Go版の画面とファイル選択には、macOSのCocoa、WindowsのWin32、UbuntuのGTK 3を使います。ブラウザやPythonは不要です。

## 使い方

1. [Releases](https://github.com/ryuya0124/TtT_ScoreInput/releases) から利用環境に合うファイルをダウンロードします。Windows 11 x64・ARM64、Ubuntu x64では展開して起動します。macOSではApple Silicon用（`macos-arm64`）またはIntel用（`macos-x64`）のDMGを開き、中のアプリを「アプリケーション」にコピーします。
2. [TetoteConnect-ClearSheet](https://github.com/neco0814/TetoteConnect-ClearSheet/releases) の `TtT_ClearSheet.xlsx` と、[TetoteConnect-Score](https://github.com/3-show/TetoteConnect-Score) または [TetoconeScoreDataTool](https://github.com/chespins/TetoconeScoreDataTool) で出力したUTF-8のCSVを用意します。
3. **Excelファイルは上書きされます。** 必要に応じてコピーを作り、Excelで開いている場合は閉じます。
4. 2ファイルをアプリにドラッグ＆ドロップするか、「参照」で選択します。パスの直接入力もできます。
5. 「処理を開始」を押します。更新した譜面数と、シートに見つからなかった曲名を確認できます。

起動時と「デフォルトに設定」を押したときに、実行ファイルのあるフォルダ（macOSでは `.app` の隣）から `TtT_ClearSheet.xlsx` と名前順で最初のCSVを選択します。「パスをリセット」は選択を解除します。

## 判定

| 表記 | 判定 |
| --- | --- |
| AP | All Perfect |
| FC | Full Combo |
| CL | Clear |
| FL | Failed |

AP、FC、CL、FLの順で、最も良い結果を残します。クリアの基準はSTANDARDが50万、EXPERTが60万、ULTIMATEとCONNECTが70万、MANIACが80万です。未対応の難易度はスキップします。

`ClearSheet`（なければ先頭シート）の2行目に `Title` と、I〜M列に `S E U M C` が必要です。曲名の末尾の空白は無視します。変更がない場合は保存しません。入力エラーや判定欄の数式などを検出した場合は上書きを中止します。

[ビルドとテスト](DEVELOPMENT.md) · [作者](https://x.com/_ryuya_0124) · [ライセンス](LICENSE)
