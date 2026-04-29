"""
minutes-maker — 議事録自動生成ツール
音声ファイル → Whisper文字起こし → Ollama要約 → Word文書出力

Usage:
    python minutes.py audio.mp3
    python minutes.py audio.wav --model base --lang ja
    python minutes.py audio.mp3 --output my_minutes.docx
"""

import argparse
import json
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path

try:
    import whisper
except ImportError:
    print("[ERROR] whisper not installed. Run:")
    print("  pip install openai-whisper")
    sys.exit(1)

try:
    import httpx
except ImportError:
    print("[ERROR] httpx not installed. Run:")
    print("  pip install httpx")
    sys.exit(1)


OLLAMA_HOST = "http://localhost:11434"
OLLAMA_MODEL = "llama3.2"

SUMMARY_PROMPT = """以下は会議の文字起こしです。以下の形式で議事録を作成してください。

必ず以下のJSON形式のみで返答してください（他のテキストは不要）:
{{
  "title": "会議タイトル（内容から推測）",
  "summary": "会議の概要（3-5文）",
  "decisions": ["決定事項1", "決定事項2"],
  "todos": [
    {{"task": "タスク内容", "owner": "担当者（不明な場合は空文字）", "due": "期限（不明な場合は空文字）"}}
  ],
  "key_points": ["重要ポイント1", "重要ポイント2", "重要ポイント3"]
}}

文字起こし:
{transcript}
"""


def transcribe(audio_path: str, model_name: str = "base", language: str = "ja") -> str:
    """Whisperで音声を文字起こしする"""
    print(f"[1/3] 文字起こし中... (モデル: {model_name})")
    model = whisper.load_model(model_name)
    result = model.transcribe(audio_path, language=language, verbose=False)
    print(f"      完了 ({len(result['text'])} 文字)")
    return result["text"]


def summarize(transcript: str, model: str = OLLAMA_MODEL) -> dict:
    """Ollamaで議事録を構造化する"""
    print(f"[2/3] AI要約中... (モデル: {model})")
    prompt = SUMMARY_PROMPT.format(transcript=transcript)

    try:
        r = httpx.post(
            f"{OLLAMA_HOST}/api/generate",
            json={"model": model, "prompt": prompt, "stream": False},
            timeout=120,
        )
        r.raise_for_status()
        raw = r.json()["response"].strip()

        # JSONを抽出
        if "```" in raw:
            raw = raw.split("```")[1]
            if raw.startswith("json"):
                raw = raw[4:]

        data = json.loads(raw)
        print("      完了")
        return data

    except Exception as e:
        print(f"      [WARN] AI要約エラー: {e}")
        # フォールバック
        return {
            "title": "会議議事録",
            "summary": transcript[:300] + "...",
            "decisions": [],
            "todos": [],
            "key_points": [],
        }


def build_docx(data: dict, transcript: str, output_path: str, date_str: str):
    """Node.jsでWord文書を生成する"""
    print(f"[3/3] Word文書を生成中...")

    # TODOテーブル行を生成
    todo_rows = ""
    for i, t in enumerate(data.get("todos", [])):
        bg = "F9F9F9" if i % 2 == 0 else "FFFFFF"
        todo_rows += f"""
        new TableRow({{
          children: [
            new TableCell({{ borders, width: {{ size: 4680, type: WidthType.DXA }},
              shading: {{ fill: "{bg}", type: ShadingType.CLEAR }},
              margins: {{ top: 80, bottom: 80, left: 120, right: 120 }},
              children: [new Paragraph({{ children: [new TextRun("{t.get('task','').replace('"', '\\"')}")]}})] }}),
            new TableCell({{ borders, width: {{ size: 2340, type: WidthType.DXA }},
              shading: {{ fill: "{bg}", type: ShadingType.CLEAR }},
              margins: {{ top: 80, bottom: 80, left: 120, right: 120 }},
              children: [new Paragraph({{ children: [new TextRun("{t.get('owner','').replace('"', '\\"')}")]}})] }}),
            new TableCell({{ borders, width: {{ size: 2340, type: WidthType.DXA }},
              shading: {{ fill: "{bg}", type: ShadingType.CLEAR }},
              margins: {{ top: 80, bottom: 80, left: 120, right: 120 }},
              children: [new Paragraph({{ children: [new TextRun("{t.get('due','').replace('"', '\\"')}")]}})] }}),
          ]
        }}),"""

    # 決定事項・重要ポイントを箇条書きに
    def bullet_items(items):
        return "\n".join([
            f'new Paragraph({{ numbering: {{ reference: "bullets", level: 0 }}, children: [new TextRun("{i.replace(chr(34), chr(39))}")]}}),\n'
            for i in items
        ]) if items else 'new Paragraph({ children: [new TextRun("なし")] }),'

    decisions_js = bullet_items(data.get("decisions", []))
    keypoints_js = bullet_items(data.get("key_points", []))

    transcript_escaped = transcript.replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n")[:3000]

    js = f"""
const fs = require('fs');
const {{ Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
         AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
         LevelFormat }} = require('docx');

const border = {{ style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" }};
const borders = {{ top: border, bottom: border, left: border, right: border }};
const headerBorder = {{ style: BorderStyle.SINGLE, size: 1, color: "4472C4" }};
const headerBorders = {{ top: headerBorder, bottom: headerBorder, left: headerBorder, right: headerBorder }};

const doc = new Document({{
  numbering: {{
    config: [
      {{ reference: "bullets",
        levels: [{{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: {{ paragraph: {{ indent: {{ left: 720, hanging: 360 }} }} }} }}] }},
    ]
  }},
  styles: {{
    default: {{ document: {{ run: {{ font: "Arial", size: 22 }} }} }},
    paragraphStyles: [
      {{ id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: {{ size: 32, bold: true, font: "Arial", color: "2E5090" }},
        paragraph: {{ spacing: {{ before: 300, after: 120 }}, outlineLevel: 0 }} }},
      {{ id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: {{ size: 26, bold: true, font: "Arial", color: "4472C4" }},
        paragraph: {{ spacing: {{ before: 240, after: 80 }}, outlineLevel: 1 }} }},
    ]
  }},
  sections: [{{
    properties: {{
      page: {{
        size: {{ width: 11906, height: 16838 }},
        margin: {{ top: 1440, right: 1440, bottom: 1440, left: 1440 }}
      }}
    }},
    children: [
      // タイトル
      new Paragraph({{
        alignment: AlignmentType.CENTER,
        spacing: {{ after: 60 }},
        children: [new TextRun({{ text: "{data.get('title', '会議議事録').replace('"', '\\"')}", bold: true, size: 40, font: "Arial", color: "1F3864" }})]
      }}),
      new Paragraph({{
        alignment: AlignmentType.CENTER,
        spacing: {{ after: 400 }},
        children: [new TextRun({{ text: "議事録　{date_str}", size: 22, font: "Arial", color: "666666" }})]
      }}),

      // 概要
      new Paragraph({{ heading: HeadingLevel.HEADING_1, children: [new TextRun("📋 概要")] }}),
      new Paragraph({{
        spacing: {{ after: 240 }},
        children: [new TextRun("{data.get('summary', '').replace(chr(10), ' ').replace('"', '\\"')}")]
      }}),

      // 重要ポイント
      new Paragraph({{ heading: HeadingLevel.HEADING_1, children: [new TextRun("🔑 重要ポイント")] }}),
      {keypoints_js}
      new Paragraph({{ spacing: {{ after: 120 }}, children: [] }}),

      // 決定事項
      new Paragraph({{ heading: HeadingLevel.HEADING_1, children: [new TextRun("✅ 決定事項")] }}),
      {decisions_js}
      new Paragraph({{ spacing: {{ after: 120 }}, children: [] }}),

      // TODOテーブル
      new Paragraph({{ heading: HeadingLevel.HEADING_1, children: [new TextRun("📌 TODO")] }}),
      new Table({{
        width: {{ size: 9026, type: WidthType.DXA }},
        columnWidths: [4680, 2173, 2173],
        rows: [
          new TableRow({{
            tableHeader: true,
            children: [
              new TableCell({{ borders: headerBorders, width: {{ size: 4680, type: WidthType.DXA }},
                shading: {{ fill: "4472C4", type: ShadingType.CLEAR }},
                margins: {{ top: 80, bottom: 80, left: 120, right: 120 }},
                children: [new Paragraph({{ children: [new TextRun({{ text: "タスク", bold: true, color: "FFFFFF" }})]}})] }}),
              new TableCell({{ borders: headerBorders, width: {{ size: 2173, type: WidthType.DXA }},
                shading: {{ fill: "4472C4", type: ShadingType.CLEAR }},
                margins: {{ top: 80, bottom: 80, left: 120, right: 120 }},
                children: [new Paragraph({{ children: [new TextRun({{ text: "担当者", bold: true, color: "FFFFFF" }})]}})] }}),
              new TableCell({{ borders: headerBorders, width: {{ size: 2173, type: WidthType.DXA }},
                shading: {{ fill: "4472C4", type: ShadingType.CLEAR }},
                margins: {{ top: 80, bottom: 80, left: 120, right: 120 }},
                children: [new Paragraph({{ children: [new TextRun({{ text: "期限", bold: true, color: "FFFFFF" }})]}})] }}),
            ]
          }}),
          {todo_rows if todo_rows else '''
          new TableRow({ children: [
            new TableCell({ borders, width: { size: 9026, type: WidthType.DXA },
              margins: { top: 80, bottom: 80, left: 120, right: 120 },
              children: [new Paragraph({ children: [new TextRun("TODOなし")] })] }),
          ]}),'''}
        ]
      }}),
      new Paragraph({{ spacing: {{ after: 240 }}, children: [] }}),

      // 文字起こし全文
      new Paragraph({{ heading: HeadingLevel.HEADING_1, children: [new TextRun("📝 文字起こし（全文）")] }}),
      new Paragraph({{
        spacing: {{ after: 120 }},
        children: [new TextRun({{ text: "{transcript_escaped}", size: 18, color: "444444" }})]
      }}),
    ]
  }}]
}});

Packer.toBuffer(doc).then(buffer => {{
  fs.writeFileSync("{output_path}", buffer);
  console.log("OK: " + "{output_path}");
}}).catch(e => {{
  console.error("ERROR: " + e.message);
  process.exit(1);
}});
"""

    # 一時ファイルをプロジェクトフォルダに書いて実行（node_modulesを見つけるため）
    project_dir = Path(__file__).parent
    tmp_js = project_dir / "_tmp_minutes.js"
    tmp_js.write_text(js, encoding="utf-8")

    result = subprocess.run(["node", str(tmp_js)], capture_output=True, text=True, cwd=str(project_dir))
    tmp_js.unlink()

    if result.returncode != 0:
        print(f"[ERROR] Word生成失敗: {result.stderr}")
        sys.exit(1)

    print(f"      完了")


def build_visual(data: dict, output_path: str, date_str: str):
    """図解サマリーHTMLを生成してPNGに変換する"""
    print(f"[4/4] 図解サマリーを生成中...")

    title = data.get("title", "会議議事録").replace("<", "&lt;").replace(">", "&gt;")
    summary = data.get("summary", "").replace("<", "&lt;").replace(">", "&gt;")

    def make_cards(items, icon, color):
        if not items:
            return f'<div class="card" style="background:{color}20;border-left:4px solid {color}"><span class="card-icon">{icon}</span><span>なし</span></div>'
        return "".join([
            f'<div class="card" style="background:{color}20;border-left:4px solid {color}"><span class="card-icon">{icon}</span><span>{i.replace("<","&lt;").replace(">","&gt;")}</span></div>'
            for i in items
        ])

    def make_todos(todos):
        if not todos:
            return '<div class="todo-item"><span class="todo-task">なし</span></div>'
        return "".join([
            f'''<div class="todo-item">
              <span class="todo-task">{t.get("task","").replace("<","&lt;")}</span>
              <span class="todo-meta">{("👤 " + t.get("owner","")) if t.get("owner") else ""}</span>
              <span class="todo-meta todo-due">{("📅 " + t.get("due","")) if t.get("due") else ""}</span>
            </div>'''
            for t in todos
        ])

    html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  @import url('https://fonts.googleapis.com/css2?family=Noto+Sans+JP:wght@400;500;700&display=swap');
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: 'Noto Sans JP', sans-serif; background: #f0f4f8; padding: 32px; width: 900px; }}
  .wrapper {{ background: white; border-radius: 16px; overflow: hidden; box-shadow: 0 4px 24px rgba(0,0,0,0.10); }}
  .header {{ background: linear-gradient(135deg, #1e3a5f, #2e6da4); color: white; padding: 28px 32px; }}
  .header-label {{ font-size: 11px; letter-spacing: 0.15em; text-transform: uppercase; opacity: 0.7; margin-bottom: 6px; }}
  .header-title {{ font-size: 26px; font-weight: 700; margin-bottom: 6px; }}
  .header-date {{ font-size: 13px; opacity: 0.8; }}
  .body {{ padding: 28px 32px; }}
  .summary-box {{ background: #f8fafc; border-radius: 10px; padding: 16px 20px; margin-bottom: 24px; color: #444; font-size: 14px; line-height: 1.7; border-left: 4px solid #2e6da4; }}
  .grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 20px; margin-bottom: 20px; }}
  .section-title {{ font-size: 12px; font-weight: 700; letter-spacing: 0.1em; text-transform: uppercase; color: #888; margin-bottom: 10px; }}
  .card {{ display: flex; align-items: flex-start; gap: 10px; padding: 10px 14px; border-radius: 8px; font-size: 13px; line-height: 1.5; margin-bottom: 8px; color: #333; }}
  .card-icon {{ font-size: 16px; flex-shrink: 0; margin-top: 1px; }}
  .todo-section {{ margin-top: 4px; }}
  .todo-item {{ display: flex; align-items: center; gap: 10px; padding: 10px 14px; background: #fff8e1; border-left: 4px solid #f59e0b; border-radius: 8px; margin-bottom: 8px; flex-wrap: wrap; }}
  .todo-task {{ font-size: 13px; font-weight: 500; color: #333; flex: 1; min-width: 150px; }}
  .todo-meta {{ font-size: 12px; color: #777; }}
  .todo-due {{ color: #e07b00; font-weight: 500; }}
  .footer {{ background: #f8fafc; padding: 12px 32px; font-size: 11px; color: #aaa; text-align: right; letter-spacing: 0.05em; }}
</style>
</head>
<body>
<div class="wrapper">
  <div class="header">
    <div class="header-label">Meeting Minutes</div>
    <div class="header-title">{title}</div>
    <div class="header-date">{date_str}</div>
  </div>
  <div class="body">
    <div class="summary-box">{summary}</div>
    <div class="grid">
      <div>
        <div class="section-title">🔑 Key Points</div>
        {make_cards(data.get("key_points", []), "•", "#2e6da4")}
      </div>
      <div>
        <div class="section-title">✅ Decisions</div>
        {make_cards(data.get("decisions", []), "✓", "#16a34a")}
      </div>
    </div>
    <div class="todo-section">
      <div class="section-title">📌 TODO</div>
      {make_todos(data.get("todos", []))}
    </div>
  </div>
  <div class="footer">Generated by Minutes Maker</div>
</div>
</body>
</html>"""

    # HTMLファイル保存
    html_path = Path(output_path).with_suffix(".html")
    html_path.write_text(html, encoding="utf-8")

    # PlaywrightでPNG変換
    png_path = Path(output_path).with_suffix(".png")
    try:
        from playwright.sync_api import sync_playwright
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = browser.new_page(viewport={"width": 964, "height": 800})
            page.goto(f"file:///{html_path.resolve()}")
            page.wait_for_timeout(500)
            page.locator(".wrapper").screenshot(path=str(png_path))
            browser.close()
        html_path.unlink()
        print(f"      完了 → {png_path.name}")
        return str(png_path)
    except ImportError:
        print(f"      [INFO] Playwright未インストール → HTMLとして保存: {html_path.name}")
        print(f"      PNG化するには: pip install playwright && playwright install chromium")
        return str(html_path)
    except Exception as e:
        print(f"      [WARN] PNG変換失敗: {e} → HTMLとして保存")
        return str(html_path)


def main():
    parser = argparse.ArgumentParser(description="議事録自動生成ツール")
    parser.add_argument("audio", help="音声ファイルパス (MP3/WAV/M4A)")
    parser.add_argument("--model", default="base", choices=["tiny", "base", "small", "medium"],
                        help="Whisperモデル (default: base)")
    parser.add_argument("--lang", default="ja", help="言語 (default: ja)")
    parser.add_argument("--output", default="", help="出力ファイル名 (default: 自動生成)")
    parser.add_argument("--ollama-model", default=OLLAMA_MODEL, help=f"Ollamaモデル (default: {OLLAMA_MODEL})")
    parser.add_argument("--no-visual", action="store_true", help="図解サマリーを生成しない")
    args = parser.parse_args()

    audio_path = Path(args.audio)
    if not audio_path.exists():
        print(f"[ERROR] ファイルが見つかりません: {audio_path}")
        sys.exit(1)

    date_str = datetime.now().strftime("%Y年%m月%d日")
    output_path = args.output or f"minutes_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"

    print(f"\n{'='*50}")
    print(f"  Minutes Maker")
    print(f"  入力: {audio_path.name}")
    print(f"  出力: {output_path}")
    print(f"{'='*50}\n")

    # 1. 文字起こし
    transcript = transcribe(str(audio_path), args.model, args.lang)

    # 2. AI要約
    data = summarize(transcript, args.ollama_model)

    # 3. Word出力
    build_docx(data, transcript, output_path, date_str)

    # 4. 図解サマリー
    visual_path = None
    if not args.no_visual:
        visual_path = build_visual(data, output_path, date_str)

    print(f"\n{'='*50}")
    print(f"  ✅ 完了!")
    print(f"  📄 {output_path}")
    if visual_path:
        print(f"  🖼️  {Path(visual_path).name}")
    print(f"{'='*50}\n")


if __name__ == "__main__":
    main()

