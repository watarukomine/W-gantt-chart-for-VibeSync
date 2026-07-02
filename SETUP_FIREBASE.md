# VibeSync を Firebase でチーム利用できるようにする

VibeSyncはデフォルトでは「デモモード」（ブラウザ内保存のみ・ログイン不要）で動作します。
Firebaseプロジェクトを設定すると、以下が可能になります。

- メール/パスワードでのアカウント作成・ログイン
- チームの作成、招待コードによるチームへの参加
- メンバー・タスク・活動・コメントのリアルタイム共有（複数人・複数チーム対応）
- Firebase Hosting への本番デプロイ（GitHub Pagesの代わりに使えます）

すべて **Firebaseの無料枠（Sparkプラン）** の範囲で動作し、Cloud Functionsは不要です。

## 1. Firebaseプロジェクトを作成する

1. https://console.firebase.google.com/ を開き、「プロジェクトを追加」
2. プロジェクト名を入力（例：`vibesync-teamw`）して作成
3. 左メニュー「Authentication」→「Sign-in method」タブ→「メール/パスワード」を有効化
4. 左メニュー「Firestore Database」→「データベースの作成」→ 本番環境モードで開始（ロケーションは `asia-northeast1` など任意）

## 2. Webアプリを登録して設定値を取得する

1. プロジェクト設定（歯車アイコン）→「全般」タブ→「アプリを追加」→ Web（`</>`）を選択
2. アプリのニックネームを入力して登録（Firebase Hostingの設定は後回しでOK）
3. 表示された `firebaseConfig` の値をコピーする

## 3. `firebase-config.js` を編集する

リポジトリ直下の `firebase-config.js` を開き、`YOUR_...` の部分を手順2でコピーした値に置き換えて保存します。

```js
const firebaseConfig = {
    apiKey: "AIza...",
    authDomain: "vibesync-teamw.firebaseapp.com",
    projectId: "vibesync-teamw",
    storageBucket: "vibesync-teamw.appspot.com",
    messagingSenderId: "123456789",
    appId: "1:123456789:web:xxxxxxxx"
};
```

> この値は公開して問題ありません（Firebaseの仕様上、Web設定値は秘密情報ではありません）。
> アクセス制御は `firestore.rules`（このリポジトリに同梱）と Authentication が担います。

## 4. Firebase CLIでルールとサイトをデプロイする

```bash
npm install -g firebase-tools
firebase login

# .firebaserc の "YOUR_PROJECT_ID" を実際のプロジェクトIDに置き換えてから:
firebase deploy --only firestore:rules
firebase deploy --only hosting
```

デプロイ後に表示されるURL（`https://<project-id>.web.app`）が本番URLになります。
GitHub Pagesと並行運用しても問題ありません（どちらも同じ `firebase-config.js` を参照します）。

## 5. チームの使い方

1. サイトを開き、「新規登録」でアカウントを作成
2. 「チームを作成」でチーム名を入力 → 招待コード（6桁）が発行されます
3. ヘッダー右上のチーム名バッジ横のコピーボタンから招待コードをコピーし、他のメンバーに共有
4. 他のメンバーはアカウント作成後、「招待コードで参加」からそのコードを入力してチームに参加

同じチームに参加したメンバー同士は、メンバー・タスク・活動・コメントがリアルタイムで同期されます。

## 既知の制限事項（今後の拡張余地）

- 招待コードの参加処理はクライアント側のFirestoreルールで検証しているため、Cloud Functions
  を使った厳格な検証(メンバー配列の改ざん防止など) は行っていません。社外向けに広く配布する
  SaaSとして展開する場合は、Cloud Functions + App Check の導入を推奨します。
- チームデータは1チーム1ドキュメントに集約しています（Firestoreの1ドキュメント1MiB制限内で、
  数十人規模のチーム・数百件のタスクなら十分収まりますが、非常に大規模な組織ではサブコレクション
  への分割を検討してください）。
- 課金・サブスクリプション管理は含まれていません。SaaSとして課金する場合は Stripe 等の
  決済サービスとの連携を別途追加してください。
