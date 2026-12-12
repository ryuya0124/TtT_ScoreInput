# 開発手順

Go 1.27.5、Cコンパイラ、各OSのデスクトップ開発環境を使用します。WindowsではMinGW-w64、macOSではXcode Command Line Tools、Ubuntuでは以下を用意します。

```sh
sudo apt install build-essential libgl1-mesa-dev xorg-dev libxkbcommon-dev fonts-noto-cjk
```

```sh
go mod download
go mod verify
go vet ./...
go test -count=1 ./...
go build .
```

FyneでGUIを描画し、Excelizeでブックを処理します。macOSのアプリバンドルは `scripts/build-macos.sh` で作成できます。Windowsのコンソールを非表示にするには `go build -ldflags="-H windowsgui" .` を使用します。

## 配布シートでの回帰テスト

[TetoteConnect-ClearSheet 1.2.17](https://github.com/neco0814/TetoteConnect-ClearSheet/releases/tag/1.2.17) の未編集のファイルを指定します。テストは一時ディレクトリ内のコピーに書き込み、集計式、キャッシュ、書式、テーブルも検査します。

```sh
TTT_CLEARSHEET=/path/to/TtT_ClearSheet.xlsx go test -count=1 -v ./internal/score
```

## 配布

mainへのpush、プルリクエスト、手動実行で3 OSのテストとビルドを行います。`vX.Y.Z` タグではmacOS版をfastlane matchのDeveloper IDで署名し、アプリとDMGの公証・ステープル後に3 OSの成果物をGitHub Releasesへ公開します。
