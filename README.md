# Slack Add Channel Members

Slackチャンネルにメンバーを追加するためのユーティリティツールです。

## セットアップ

```bash
npm install
npm run build
```

## 使い方

### 環境変数

- `SLACK_TOKEN`: Slack Bot Token (必須)
- `SLACK_CHANNEL_ID`: チャンネルID (必須)
- `SLACK_USER_IDS`: 追加するユーザーIDのカンマ区切りリスト (オプション)

### 実行

```bash
# メンバーを追加
SLACK_TOKEN=xoxb-xxx SLACK_CHANNEL_ID=C0AJLFKGYQ4 SLACK_USER_IDS=U123,U456 npm start

# 現在のチャンネルメンバーを取得
SLACK_TOKEN=xoxb-xxx SLACK_CHANNEL_ID=C0AJLFKGYQ4 npm start
```

### プログラムから使用

```typescript
import { addChannelMembers, getChannelMembers } from 'slack-add-channel-members';

// メンバーを追加
const result = await addChannelMembers(token, channelId, ['U123', 'U456']);

// チャンネルメンバーを取得
const members = await getChannelMembers(token, channelId);
```

## 必要なSlack権限

- `channels:read` - パブリックチャンネルの情報を読み取る
- `channels:manage` - パブリックチャンネルにメンバーを招待する
- `groups:read` - プライベートチャンネルの情報を読み取る
- `groups:write` - プライベートチャンネルにメンバーを招待する
- `users:read` - ワークスペースのユーザー一覧を取得する
