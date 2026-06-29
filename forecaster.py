import anthropic
import argparse
import re
from datetime import date
from pathlib import Path
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

load_dotenv()
if not Path(".env").exists():
    load_dotenv(Path(__file__).parent.parent / "customs-invoice-checker" / ".env")

# BCO推定係数（一般スポットレートに対する直契約割引率）
BCO_LOW_FACTOR = 0.70   # 大口・長期契約荷主の下限
BCO_HIGH_FACTOR = 0.85  # 一般的なBCO直契約の上限

SYSTEM_PROMPT = """
あなたは国際海上・航空貨物の運賃動向に精通した物流アナリストです。
指定された発地・仕向地の路線について、Web検索で最新の市況情報・業界予測を収集し、
以下の形式で運賃動向レポートを作成してください。

Freightos Baltic Index（FBX）、Drewry World Container Index、上海コンテナ運賃指数（SCFI）、
各フォワーダーの市況レポート、業界ニュース等を参考にしてください。

出力形式（Markdown）：

## 🚢 運賃動向・予測レポート
**路線：** [発地] → [仕向地]
**コンテナタイプ：** [タイプ]
**予測対象年：** [年]年

### 1. 現状レート水準（概算）

#### 一般市場レート（スポット・NVOCC経由）
- 現在の市場スポットレート帯（USD/40FT）
- 前年同期比の増減

#### BCO推定レート（参考）
※ 本節はプログラム側で自動計算して挿入するため、ここでは記載不要。

### 2. 過去1年のトレンド
- 上昇・下降・横ばいの傾向と主な転換点
- 主な変動要因（紅海・スエズ迂回、需給変化、季節要因等）

### 3. [年]年の運賃予測（一般市場レート）
| シナリオ | 予測レンジ（USD/40FT） | 確率感 |
|---|---|---|
| 強気（上昇） | xxx〜xxx | xx% |
| 中立（横ばい） | xxx〜xxx | xx% |
| 弱気（下落） | xxx〜xxx | xx% |

### 4. 主な変動要因
- **需給面：** 新造船竣工スケジュール、船腹量動向
- **地政学リスク：** 航路制約・迂回リスク
- **需要面：** 荷動き需要・季節性

### 5. 実務上の対応策
- スポット vs 長期契約の推奨比率
- 発注・輸送タイミングの留意点
- フォワーダー選定・交渉のポイント

末尾に免責事項を付記する。
"""

DISCLAIMER = (
    "本レポートは公開市場データおよびClaude APIによるWeb検索・分析結果です。"
    "一般市場レートはスポット・NVOCC経由の公開指数ベースであり、"
    "BCO推定レートはスポット比▲15〜30%を目安とした参考試算値です。"
    "実際の運賃は個別契約条件・市況変動・地政学リスク等により大きく異なります。"
    "最終的な運賃交渉・契約判断は必ずキャリアまたはフォワーダーの正式見積もりをご確認ください。"
)


def research_freight_trend(origin: str, destination: str, container_type: str, year: int) -> str:
    client = anthropic.Anthropic()

    response = client.beta.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=8192,
        system=SYSTEM_PROMPT,
        messages=[
            {
                "role": "user",
                "content": (
                    f"以下の路線の運賃動向と{year}年の予測レポートを作成してください。\n\n"
                    f"発地：{origin}\n"
                    f"仕向地：{destination}\n"
                    f"コンテナタイプ：{container_type}\n"
                    f"予測対象年：{year}年\n\n"
                    f"Web検索で最新の運賃動向・市況データ・業界予測を調べてからレポートを作成してください。"
                    f"セクション1の一般市場レートには必ずスポットレートの数値レンジ（USD/40FT）を記載してください。"
                ),
            }
        ],
        tools=[{"type": "web_search_20250305", "name": "web_search"}],
        betas=["web-search-2025-03-05"],
    )

    result = ""
    sources: list[dict] = []

    for block in response.content:
        # 本文テキスト
        if hasattr(block, "text"):
            result += block.text
        # Web検索結果ブロック（URLを収集）
        if getattr(block, "type", "") == "web_search_tool_result":
            for item in getattr(block, "content", []):
                url = getattr(item, "url", None)
                title = getattr(item, "title", None)
                if url and url not in [s["url"] for s in sources]:
                    sources.append({"title": title or url, "url": url})

    # 参照URLセクションを末尾に追加
    if sources:
        result += "\n\n### 参照URL\n\n"
        for i, s in enumerate(sources, 1):
            result += f"{i}. [{s['title']}]({s['url']})\n"

    return result


def extract_spot_range(text: str):
    """レポート本文からスポットレートの数値レンジを抽出する"""
    patterns = [
        r"USD[^\d]*(\d{3,5})[^\d～〜\-–]+[～〜\-–][^\d]*(\d{3,5})",
        r"(\d{3,5})[^\d]*[～〜\-–][^\d]*(\d{3,5})[^\d]*USD",
        r"(\d{3,5})〜(\d{3,5})",
        r"(\d{3,5})～(\d{3,5})",
    ]
    for pat in patterns:
        m = re.search(pat, text[:2000])
        if m:
            lo, hi = int(m.group(1)), int(m.group(2))
            if 200 <= lo <= 10000 and 200 <= hi <= 10000 and lo < hi:
                return lo, hi
    return None


def build_bco_section(spot_low: int, spot_high: int) -> str:
    bco_low = int(spot_low * BCO_LOW_FACTOR)
    bco_high = int(spot_high * BCO_HIGH_FACTOR)
    return (
        f"\n#### BCO推定レート（参考・直契約荷主向け）\n\n"
        f"| 区分 | 推定レンジ（USD/40FT） | 根拠 |\n"
        f"|---|---|---|\n"
        f"| 一般市場（スポット） | {spot_low:,}〜{spot_high:,} | 公開指数ベース |\n"
        f"| BCO直契約（推定） | {bco_low:,}〜{bco_high:,} | スポット比▲15〜30% |\n\n"
        f"> BCO（Beneficial Cargo Owner）直契約レートはキャリアとの年間交渉で決まる非公開値です。"
        f"上記は一般的な割引幅（▲15〜30%）を適用した参考試算値です。"
        f"実際の交渉状況・荷量規模・契約期間により異なります。\n"
    )


def inject_bco_section(report: str, spot_low: int, spot_high: int) -> str:
    """セクション1の直後にBCO推定節を挿入する"""
    bco_block = build_bco_section(spot_low, spot_high)
    marker = "#### BCO推定レート（参考）\n※ 本節はプログラム側で自動計算して挿入するため、ここでは記載不要。"
    if marker in report:
        return report.replace(marker, bco_block.strip())
    # マーカーがない場合は「### 2.」の直前に挿入
    return re.sub(r"(### 2\.)", bco_block + r"\1", report, count=1)


def save_word(report: str, origin: str, destination: str,
              container_type: str, year: int) -> Path:
    doc = Document()

    # 余白設定
    for section in doc.sections:
        section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(2.5)

    today = date.today().strftime("%Y年%m月%d日")

    # 表紙タイトル
    title = doc.add_heading("海上運賃動向・予測レポート", level=0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    meta = doc.add_paragraph()
    meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    meta.add_run(
        f"路線：{origin} → {destination}　|　{container_type}　|　{year}年予測\n作成日：{today}"
    ).font.size = Pt(11)

    doc.add_paragraph()

    # Markdown → Word 変換（簡易）
    lines = report.split("\n")
    i = 0
    in_table = False
    table_rows: list[list[str]] = []

    def flush_table():
        nonlocal in_table, table_rows
        if not table_rows:
            return
        cols = len(table_rows[0])
        tbl = doc.add_table(rows=len(table_rows), cols=cols)
        tbl.style = "Table Grid"
        for r_idx, row in enumerate(table_rows):
            for c_idx, cell_text in enumerate(row):
                cell = tbl.cell(r_idx, c_idx)
                cell.text = cell_text.strip()
                run = cell.paragraphs[0].runs
                if run and r_idx == 0:
                    run[0].bold = True
        doc.add_paragraph()
        in_table = False
        table_rows.clear()

    while i < len(lines):
        line = lines[i]

        # テーブル行
        if line.startswith("|"):
            parts = [p for p in line.split("|") if p.strip() != ""]
            if all(set(p.strip()) <= set("-: ") for p in parts):
                i += 1
                continue
            in_table = True
            table_rows.append(parts)
            i += 1
            continue

        if in_table:
            flush_table()

        # 見出し
        if line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=1)
        elif line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=2)
        elif line.startswith("#### "):
            doc.add_heading(line[5:].strip(), level=3)
        elif line.startswith("> "):
            p = doc.add_paragraph(style="Quote")
            p.add_run(line[2:].strip())
        elif re.match(r"^\d+\. \[", line):
            # 参照URLリスト：番号付きリンク行
            m = re.match(r"^(\d+)\. \[(.+?)\]\((.+?)\)", line)
            if m:
                p = doc.add_paragraph(style="List Number")
                p.add_run(f"{m.group(2)} ")
                run = p.add_run(m.group(3))
                run.font.color.rgb = RGBColor(0x00, 0x56, 0xCC)
                run.font.size = Pt(9)
            else:
                p = doc.add_paragraph(style="List Number")
                p.add_run(line.strip())
        elif line.startswith("- ") or line.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            content = line[2:].strip()
            _add_inline(p, content)
        elif line.strip() == "---":
            doc.add_paragraph("─" * 40)
        elif line.strip():
            p = doc.add_paragraph()
            _add_inline(p, line.strip())
        else:
            pass  # 空行はスキップ（段落は自動）

        i += 1

    if in_table:
        flush_table()

    # 免責事項
    doc.add_paragraph()
    doc.add_heading("免責事項", level=3)
    disc_p = doc.add_paragraph()
    disc_run = disc_p.add_run(DISCLAIMER)
    disc_run.font.size = Pt(9)
    disc_run.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    out_dir = Path(__file__).parent / "output"
    out_dir.mkdir(exist_ok=True)
    filename = f"freight_report_{origin}_{destination}_{year}.docx"
    out_path = out_dir / filename
    doc.save(out_path)
    return out_path


def _add_inline(paragraph, text: str):
    """**bold** と通常テキストを混在させて段落に追加する"""
    parts = re.split(r"(\*\*[^*]+\*\*)", text)
    for part in parts:
        if part.startswith("**") and part.endswith("**"):
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        else:
            paragraph.add_run(part)


def main():
    parser = argparse.ArgumentParser(
        description="海上運賃動向・予測レポートツール（Claude API + Web検索）"
    )
    parser.add_argument("--origin", "-o", required=True, help="発地（例：上海、バンコク）")
    parser.add_argument("--destination", "-d", required=True, help="仕向地（例：横浜、東京）")
    parser.add_argument(
        "--type", "-t", default="40FT",
        help="コンテナタイプ（例：20FT、40FT、LCL）デフォルト：40FT"
    )
    parser.add_argument("--year", "-y", type=int, default=2027, help="予測対象年（デフォルト：2027）")
    args = parser.parse_args()

    print(f"運賃動向を調査中：{args.origin} → {args.destination}（{args.type}）/ {args.year}年予測")
    print("Web検索で最新情報を収集中です。少々お待ちください...\n")

    report = research_freight_trend(args.origin, args.destination, args.type, args.year)

    # BCO推定値を挿入
    spot_range = extract_spot_range(report)
    if spot_range:
        report = inject_bco_section(report, spot_range[0], spot_range[1])
    else:
        bco_note = (
            "\n#### BCO推定レート（参考・直契約荷主向け）\n"
            "スポットレートの数値レンジが取得できなかったため自動試算をスキップしました。"
            "一般的にBCO直契約はスポット比▲15〜30%が目安です。\n"
        )
        report = re.sub(r"(### 2\.)", bco_note + r"\1", report, count=1)

    # ターミナル出力
    print(report)

    # Word出力
    word_path = save_word(report, args.origin, args.destination, args.type, args.year)
    print(f"\n📄 Wordファイル保存：{word_path}")
    print("📋 PDFにするには：Wordで開いて「ファイル → PDF として保存」またはmacOSの印刷→PDF保存")


if __name__ == "__main__":
    main()
