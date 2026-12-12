# 開発手順

Go 1.27.5、Cコンパイラ、各OSのデスクトップ開発環境を使用します。Windows x64ではMinGW-w64、macOSではXcode Command Line Tools、Ubuntuでは以下を用意します。

```sh
sudo apt install build-essential libgtk-3-dev fonts-noto-cjk
```

```sh
go mod download
go mod verify
go vet ./...
go test -count=1 ./...
go build .
```

IUP-GoでOS標準のコントロール（Cocoa、Win32、GTK 3）を使用し、Excelizeでブックを処理します。macOSのアプリバンドルは `scripts/build-macos.sh` で作成できます。Windowsのコンソールを非表示にするには `go build -ldflags="-H windowsgui" .` を使用します。

## 配布シートでの回帰テスト

[TetoteConnect-ClearSheet 1.2.17](https://github.com/neco0814/TetoteConnect-ClearSheet/releases/tag/1.2.17) の未編集のファイルを指定します。テストは一時ディレクトリ内のコピーに書き込み、集計式、キャッシュ、書式、テーブルも検査します。

```sh
TTT_CLEARSHEET=/path/to/TtT_ClearSheet.xlsx go test -count=1 -v ./internal/score
```

## 配布

Windows x64・ARM64、Ubuntu x64、macOS Intel・Apple Siliconでテストとビルドを行います。Windows ARM64は `windows-11-arm` で `CGO_ENABLED=0` を指定し、IUP-Go同梱のARM64用Win32ライブラリを使います。Windowsの両版で実行ファイルのPEヘッダーを検査します。

mainの手動実行で `notarize` を有効にすると、fastlaneで署名・公証したDMGをActionsの成果物として取得できます。`vX.Y.Z` タグではmacOS版をfastlane matchのDeveloper IDで署名し、アプリとDMGの公証・ステープル後に5種類の成果物をGitHub Releasesへ公開します。

## ネイティブ画面のテスト

`go test -tags nativeui -v -count=1 .` で実際のウィンドウを開き、パスの解除と再設定、スコア更新、再取り込み、エラー表示、保存結果まで確認します。画面のないUbuntuでは `xvfb-run -a` をコマンドの前に付けます。

公開済みの版を再ビルドするには、mainの手動実行で `release_tag` に公開タグを指定します。Intel版は `macos-26-intel` でテストし、実行ファイルが `x86_64` であることを確認します。
