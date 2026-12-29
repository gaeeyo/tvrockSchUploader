# tvrockSchUploader

TvRock の録画予定を[しょぼいカレンダー](https://cal.syoboi.jp/)にアップロードするツールです。

## 使い方

[tvrockSchUploader.js](https://github.com/gaeeyo/tvrockSchUploader/raw/main/tvrockSchUploader.js) を TvRock の作業ディレクトリに置き、TvRock のプロセスの設定に次の行を追加します。

```
MS:cscript tvrockSchUploader.js <user_id> <password> [epgurl] [slot]
```

詳しくは[ヘルプ](https://docs.cal.syoboi.jp/help/jibun-no-rokuga-yotei-wo-hyouji/)を参照してください。

## 1.2.3 への更新のお願い

1.2.2 以前は、パスワードを暗号化せずに送信します。1.2.3 以降に差し替えてください。スクリプト内の色の設定を変えている場合は、差し替えたあとに設定し直してください。

Windows XP では、1.2.3 以降は使えない見込みです（実機では未確認）。
