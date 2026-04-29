# Minutes Maker 🎙️

音声ファイルから議事録Wordを自動生成するローカルAIツール。  
Whisper（文字起こし）+ Ollama（要約）で完全ローカル動作。トークン消費ゼロ。

## 機能

- 音声ファイル（MP3/WAV/M4A）→ 自動文字起こし（Whisper）
- AI要約 → 概要・決定事項・TODO・重要ポイントを構造化
- Word文書（.docx）として出力
- 完全ローカル動作（クラウドAPI不使用）

## 必要なもの

- Python 3.10+
- [Ollama](https://ollama.com) インストール済み
- Node.js（Word生成用）
- ffmpeg（Whisper音声処理用）

## セットアップ

```powershell
# 依存パッケージ
pip install -r requirements.txt

# Node.jsパッケージ
npm install -g docx

# Ollamaモデル（推奨）
ollama pull llama3.2
```

## 使い方

```powershell
# 基本
python minutes.py meeting.mp3

# モデル指定（tiny=高速/base=標準/small=高精度）
python minutes.py meeting.wav --model small

# 出力ファイル名指定
python minutes.py meeting.mp3 --output 2026_04_29_議事録.docx

# 英語音声
python minutes.py meeting.mp3 --lang en
```

## 出力される議事録の構成

| セクション | 内容 |
|-----------|------|
| 概要 | 会議の全体サマリー |
| 重要ポイント | 主な議論点 |
| 決定事項 | 会議で決まったこと |
| TODO | タスク・担当者・期限 |
| 文字起こし全文 | 原文テキスト |

## Whisperモデルの選択

| モデル | サイズ | 速度 | 精度 |
|--------|--------|------|------|
| tiny | 39MB | 最速 | 低 |
| base | 74MB | 速い | 普通 |
| small | 244MB | 普通 | 高 |
| medium | 769MB | 遅い | 最高 |

## ライセンス

MIT License
