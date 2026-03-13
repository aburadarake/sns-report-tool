#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SNSレポート生成ツール
インサイトシートの動画リンクを自動取得し、コンテンツを含めて分析する
"""

import os
import re
import zipfile
import io
import time
from pathlib import Path

import streamlit as st
import pandas as pd
import openpyxl
from dotenv import load_dotenv

load_dotenv(dotenv_path=Path(__file__).parent.parent / ".env")

# Streamlit Cloud secrets → 環境変数 の順で読む
def _secret(key: str) -> str:
    try:
        return st.secrets[key]
    except Exception:
        return os.getenv(key, "")

ANTHROPIC_API_KEY = _secret("ANTHROPIC_API_KEY") or _secret("CLAUDE_API_KEY")
GEMINI_API_KEY    = _secret("GEMINI_API_KEY")

# ─────────────────────────────────────────────
# AI呼び出し
# ─────────────────────────────────────────────
SYSTEM_PROMPT = """あなたはSNSインフルエンサーマーケティングの専門家アナリストです。
クライアントへのレポートとして、プロフェッショナルかつ分かりやすい日本語で分析してください。
分析スタイル：結論ファースト・数値引用・HOOK/共感/信頼の観点・NEXTは具体的に。"""


def call_claude(prompt: str, api_key: str) -> str:
    import anthropic
    client = anthropic.Anthropic(api_key=api_key)
    msg = client.messages.create(
        model="claude-opus-4-6",
        max_tokens=6000,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": prompt}],
    )
    return msg.content[0].text


def call_gemini(prompt: str, api_key: str) -> str:
    from google import genai
    client = genai.Client(api_key=api_key)
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=SYSTEM_PROMPT + "\n\n" + prompt,
    )
    return response.text


def call_ai(prompt: str) -> str:
    user_key   = st.session_state.get("user_api_key", "")
    user_model = st.session_state.get("user_model", "")
    if user_key:
        return call_claude(prompt, user_key) if "Claude" in user_model else call_gemini(prompt, user_key)
    if ANTHROPIC_API_KEY:
        return call_claude(prompt, ANTHROPIC_API_KEY)
    if GEMINI_API_KEY:
        return call_gemini(prompt, GEMINI_API_KEY)
    return "❌ APIキーが設定されていません。"


# ─────────────────────────────────────────────
# Excelからハイパーリンク抽出
# ─────────────────────────────────────────────
def extract_links_from_excel(file_bytes: bytes, sheet_name: str) -> dict:
    """
    {(row_idx, col_idx): {"url": str, "display": str}} を返す
    row_idx はヘッダー行を除いたデータ行の0始まりインデックス
    """
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb[sheet_name]

    links = {}
    rows = list(ws.iter_rows())
    if not rows:
        return links

    header_row = 0  # 1行目をヘッダーとみなす
    for ri, row in enumerate(rows):
        if ri == header_row:
            continue
        data_idx = ri - 1  # データ行の0始まり
        for ci, cell in enumerate(row):
            url = None
            if cell.hyperlink:
                url = cell.hyperlink.target
            if url and is_video_url(url):
                links[(data_idx, ci)] = {
                    "url": url,
                    "display": str(cell.value or url),
                    "col_idx": ci,
                    "col_name": str(rows[header_row][ci].value or ci),
                }
    return links


def is_video_url(url: str) -> bool:
    patterns = [
        r"youtu\.be/", r"youtube\.com/watch", r"youtube\.com/shorts",
        r"tiktok\.com/", r"instagram\.com/(reel|p)/",
    ]
    return any(re.search(p, url or "") for p in patterns)


def detect_platform(url: str) -> str:
    if "youtu" in url:
        return "YouTube"
    if "tiktok" in url:
        return "TikTok"
    if "instagram" in url:
        return "Instagram"
    return "Other"


# ─────────────────────────────────────────────
# 動画コンテンツ取得
# ─────────────────────────────────────────────
def get_youtube_id(url: str) -> str | None:
    m = re.search(r"youtu\.be/([^?&]+)", url)
    if m:
        return m.group(1)
    m = re.search(r"[?&]v=([^&]+)", url)
    if m:
        return m.group(1)
    m = re.search(r"/shorts/([^?&]+)", url)
    if m:
        return m.group(1)
    return None


def fetch_youtube_transcript(video_id: str) -> str | None:
    try:
        from youtube_transcript_api import YouTubeTranscriptApi, NoTranscriptFound, TranscriptsDisabled
        try:
            transcript = YouTubeTranscriptApi.get_transcript(video_id, languages=["ja"])
        except NoTranscriptFound:
            transcript = YouTubeTranscriptApi.get_transcript(video_id, languages=["en"])
        text = " ".join([t["text"] for t in transcript])
        return text[:3000]  # 長すぎる場合は切り詰め
    except Exception:
        return None


def fetch_video_meta_ytdlp(url: str) -> dict:
    """yt-dlpでメタデータ（タイトル・説明・字幕）を取得"""
    try:
        import yt_dlp
        ydl_opts = {
            "quiet": True,
            "skip_download": True,
            "writesubtitles": False,
            "no_warnings": True,
        }
        with yt_dlp.YoutubeDL(ydl_opts) as ydl:
            info = ydl.extract_info(url, download=False)
            return {
                "title":       info.get("title", ""),
                "description": (info.get("description") or "")[:1000],
                "uploader":    info.get("uploader", ""),
                "duration":    info.get("duration", 0),
                "view_count":  info.get("view_count", 0),
                "like_count":  info.get("like_count", 0),
            }
    except Exception as e:
        return {"error": str(e)}


def fetch_video_content(url: str) -> dict:
    """URL から動画コンテンツ情報を取得してまとめる"""
    result = {"url": url, "platform": detect_platform(url)}

    # YouTube: まずトランスクリプトを試みる
    if "youtu" in url:
        vid_id = get_youtube_id(url)
        if vid_id:
            transcript = fetch_youtube_transcript(vid_id)
            if transcript:
                result["transcript"] = transcript

    # yt-dlp でメタ情報（タイトル・説明）を取得
    meta = fetch_video_meta_ytdlp(url)
    result.update(meta)
    return result


def format_video_info(row_label: str, col_label: str, info: dict) -> str:
    lines = [f"### [{info['platform']}] {row_label} / {col_label}"]
    lines.append(f"- URL: {info['url']}")
    if info.get("title"):
        lines.append(f"- タイトル: {info['title']}")
    if info.get("uploader"):
        lines.append(f"- 投稿者: {info['uploader']}")
    if info.get("description"):
        lines.append(f"- 説明文（冒頭）: {info['description'][:300]}")
    if info.get("transcript"):
        lines.append(f"- 字幕/トランスクリプト（冒頭）:\n  {info['transcript'][:800]}")
    if info.get("error"):
        lines.append(f"- 取得エラー: {info['error']}")
    return "\n".join(lines)


# ─────────────────────────────────────────────
# 分析プロンプト
# ─────────────────────────────────────────────
def build_prompt(
    df: pd.DataFrame,
    axis_col: str,
    metrics: list,
    platform_filter: str,
    context: str,
    video_sections: str,
) -> str:
    filtered = df.copy()
    if platform_filter and platform_filter != "全媒体":
        for col in df.columns:
            if "媒体" in col or col.lower() == "platform":
                filtered = filtered[filtered[col] == platform_filter]
                break

    table_md   = filtered.to_markdown(index=False)
    metrics_str = "、".join(metrics)
    axis_label  = axis_col if axis_col != "(自動)" else "KOL名 or 媒体"

    if axis_col != "(自動)" and axis_col in filtered.columns:
        axis_values = filtered[axis_col].dropna().unique().tolist()
    else:
        tcols = filtered.select_dtypes(exclude="number").columns.tolist()
        axis_values = filtered[tcols[0]].dropna().unique().tolist() if tcols else []

    axis_values_str = "、".join([str(v) for v in axis_values])

    rows_detail = "\n".join([
        "- " + "  ".join(f"{c}={row[c]}" for c in filtered.columns)
        for _, row in filtered.iterrows()
    ])

    video_block = f"""
## 動画コンテンツ情報（字幕・説明文から読み取った実際の内容）
{video_sections}
""" if video_sections.strip() else ""

    return f"""あなたはSNSマーケティングアナリストです。
以下のデータと動画コンテンツをもとに分析レポートを作成してください。

## 絶対に守るルール
- データに存在する値のみ使用。データにない人名・数値を絶対に作らないこと。
- 比較軸に登場できる対象は以下のみ: 【{axis_values_str}】
- 数値はデータから引用し、自分で計算・推測した値を使わないこと。
- 動画コンテンツが取得できている場合は、HOOKの言葉・構成・訴求内容を具体的に引用して分析すること。
{video_block}
## インサイトデータ
{table_md}

## 各行の詳細
{rows_detail}

## 分析条件
- 比較軸: {axis_label}（対象: {axis_values_str}）
- 分析指標: {metrics_str}
- 媒体: {platform_filter or '全媒体'}
- 追加コンテキスト: {context or 'なし'}

## 出力フォーマット（セクション間は必ず `---` で区切る）

各指標ごとに以下を繰り返す:

---
### 比較軸：[指標名]

[2〜3文の分析。数値を引用し、動画コンテンツ（HOOKの言葉・構成）に言及して「何が起きたか→なぜか」を記述]

**NEXT▶** [次回への具体的アクション。1文]

**Good**: [対象名] ／ [指標値]
> [Good理由。動画の具体的なHOOK・言葉・構成を引用して1〜2文]

**More**: [対象名] ／ [指標値]
> [改善点。動画の何が不足していたか具体的に1〜2文]

---

全指標の後に:

## 総括サマリー
[数値と動画コンテンツを踏まえた評価。3〜4文]

## 次回提案（優先度順）
1. [提案1]
2. [提案2]
3. [提案3]
"""


# ─────────────────────────────────────────────
# 画像ユーティリティ
# ─────────────────────────────────────────────
def load_images(uploaded_files) -> dict:
    images = {}
    for f in uploaded_files:
        if f.name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(f.read())) as z:
                for info in z.infolist():
                    if info.filename.lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".webp")):
                        images[Path(info.filename).name] = z.read(info.filename)
        elif f.name.lower().endswith((".png", ".jpg", ".jpeg", ".gif", ".webp")):
            images[f.name] = f.read()
    return images


def match_images(images: dict, kol_name: str) -> list:
    key = kol_name.replace(" ", "").replace("　", "").lower()
    return sorted(
        [(n, d) for n, d in images.items() if key in n.replace(" ", "").lower()],
        key=lambda x: x[0],
    )


# ─────────────────────────────────────────────
# UI
# ─────────────────────────────────────────────
st.set_page_config(page_title="SNSレポート生成", page_icon="📊", layout="wide")
st.title("📊 SNSレポート生成ツール")
st.caption("インサイトシートをアップロード → 動画コンテンツを自動取得 → AI分析レポート生成")

# サイドバー
with st.sidebar:
    st.header("⚙️ 設定")
    if ANTHROPIC_API_KEY or GEMINI_API_KEY:
        st.success(f"APIキー設定済み（{'Claude' if ANTHROPIC_API_KEY else 'Gemini'}）")
    else:
        st.warning("APIキーが未設定")
        m = st.selectbox("モデル", ["Claude (Anthropic)", "Gemini"])
        st.session_state["user_model"] = m
        k = st.text_input("APIキー", type="password")
        if k:
            st.session_state["user_api_key"] = k
    st.divider()
    st.markdown("""
**対応フォーマット**
- Excel (.xlsx) / CSV (.csv)

**動画リンク自動取得**
- YouTube（字幕あれば取得）
- TikTok / Instagram Reel（タイトル・説明文）
- Excelセルのハイパーリンクを検出

**シーン画像（任意）**
- PNG / JPG / ZIP
- ファイル名にKOL名 → 自動マッチング
""")

# ─── ① ファイルアップロード ───
st.subheader("① インサイトシートをアップロード")
c1, c2 = st.columns([2, 1])
with c1:
    insight_file = st.file_uploader("Excel / CSV", type=["xlsx", "xls", "csv"])

df          = None
file_bytes  = None
sheet_name  = None
video_links = {}  # {(row_idx, col_idx): link_info}

if insight_file:
    file_bytes = insight_file.read()
    try:
        if insight_file.name.endswith(".csv"):
            df = pd.read_csv(io.BytesIO(file_bytes))
        else:
            xl = pd.ExcelFile(io.BytesIO(file_bytes))
            sheets = xl.sheet_names
            with c2:
                sheet_name = st.selectbox("シート", sheets) if len(sheets) > 1 else sheets[0]
            if sheet_name is None:
                sheet_name = sheets[0]
            df = xl.parse(sheet_name)

        df = df.dropna(how="all").dropna(axis=1, how="all")
        df.columns = df.columns.astype(str).str.strip()

        # ハイパーリンク抽出（Excelのみ）
        if not insight_file.name.endswith(".csv") and sheet_name:
            try:
                video_links = extract_links_from_excel(file_bytes, sheet_name)
            except Exception as e:
                st.warning(f"リンク抽出エラー: {e}")

        st.success(f"✅ {len(df)} 行 × {len(df.columns)} 列 を読み込みました")

        if video_links:
            st.info(f"🎬 動画リンクを {len(video_links)} 件検出しました")
            link_rows = []
            for (ri, ci), linfo in video_links.items():
                row_label = str(df.iloc[ri, 0]) if ri < len(df) else f"行{ri+1}"
                link_rows.append({
                    "行": row_label,
                    "列": linfo["col_name"],
                    "プラットフォーム": detect_platform(linfo["url"]),
                    "URL": linfo["url"],
                })
            st.dataframe(pd.DataFrame(link_rows), use_container_width=True, height=150)
        else:
            st.caption("動画リンクは検出されませんでした（セルにハイパーリンクが必要です）")

        st.dataframe(df, use_container_width=True, height=230)

    except Exception as e:
        st.error(f"読み込みエラー: {e}")

st.divider()

# ─── ② シーン画像 ───
st.subheader("② 投稿シーン画像（任意）")
scene_files = st.file_uploader(
    "PNG / JPG / ZIP（ファイル名にKOL名を含めると自動紐付け）",
    type=["png", "jpg", "jpeg", "gif", "webp", "zip"],
    accept_multiple_files=True,
)
images = {}
if scene_files:
    images = load_images(scene_files)
    st.info(f"📷 {len(images)} 枚読み込み: {', '.join(list(images.keys())[:5])}")

st.divider()

# ─── ③ 分析条件 ───
st.subheader("③ 分析条件を選択")

if df is not None:
    # 数値列の自動変換
    for col in df.columns:
        if df[col].dtype == object:
            conv = df[col].astype(str).str.replace(",", "").str.replace("%", "").str.strip()
            try:
                df[col] = pd.to_numeric(conv)
            except Exception:
                pass

    all_cols     = df.columns.tolist()
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    text_cols    = df.select_dtypes(exclude="number").columns.tolist()
    metric_opts  = numeric_cols if numeric_cols else all_cols

    c1, c2, c3 = st.columns(3)
    with c1:
        plats = ["全媒体"]
        for col in all_cols:
            if "媒体" in col or col.lower() in ("platform", "media", "channel"):
                plats += df[col].dropna().unique().tolist()
                break
        platform_filter = st.selectbox("媒体フィルター", plats)

    with c2:
        axis_col = st.selectbox("比較軸（起用軸）", ["(自動)"] + text_cols,
                                help="KOL名・カテゴリなど比較したい列")

    with c3:
        default = [c for c in metric_opts if any(k in c for k in ["ENG", "リーチ", "保存", "率", "CTR", "imp"])]
        if not default:
            default = metric_opts[:min(3, len(metric_opts))]
        metrics = st.multiselect("分析指標（複数選択可）", metric_opts, default=default)

    context = st.text_area(
        "追加コンテキスト（任意）",
        placeholder="例：Instagram Feed 3名起用。前回比ENG率低下。商品：スキンケア新商品。",
        height=80,
    )

    st.divider()
    run = st.button("▶ 分析を実行", type="primary", use_container_width=True)

    # ─── ④ 実行 ───
    if run and not metrics:
        st.warning("分析指標を1つ以上選択してください")

    if run and metrics:
        # 動画コンテンツ取得
        video_sections = ""
        if video_links:
            st.info(f"🎬 動画コンテンツを取得中... ({len(video_links)}件)")
            prog = st.progress(0)
            video_results = []
            for i, ((ri, ci), linfo) in enumerate(video_links.items()):
                row_label = str(df.iloc[ri, 0]) if ri < len(df) else f"行{ri+1}"
                with st.spinner(f"取得中: {row_label} / {linfo['col_name']} ({detect_platform(linfo['url'])})"):
                    info = fetch_video_content(linfo["url"])
                    video_results.append((row_label, linfo["col_name"], info))
                prog.progress((i + 1) / len(video_links))
                time.sleep(0.3)
            prog.empty()

            video_sections = "\n\n".join([
                format_video_info(rl, cl, info)
                for rl, cl, info in video_results
            ])

            # 取得結果をexpanderで確認できるように
            with st.expander(f"取得した動画情報を確認（{len(video_results)}件）"):
                for rl, cl, info in video_results:
                    st.markdown(f"**{rl} / {cl}** ({info.get('platform','')})")
                    if info.get("title"):
                        st.caption(f"タイトル: {info['title']}")
                    if info.get("transcript"):
                        st.caption(f"字幕（冒頭）: {info['transcript'][:200]}...")
                    if info.get("description"):
                        st.caption(f"説明文（冒頭）: {info['description'][:200]}...")
                    if info.get("error"):
                        st.warning(f"取得失敗: {info['error']}")

        # AI分析
        prompt = build_prompt(df, axis_col, metrics, platform_filter, context, video_sections)
        with st.spinner("AI が分析中..."):
            result = call_ai(prompt)

        # ハルシネーション検出
        if axis_col != "(自動)" and axis_col in df.columns:
            valid_names = set(df[axis_col].dropna().astype(str).tolist())
        else:
            tcols = df.select_dtypes(exclude="number").columns.tolist()
            valid_names = set(df[tcols[0]].dropna().astype(str).tolist()) if tcols else set()

        fake = []
        for line in result.split("\n"):
            if line.startswith("**Good**") or line.startswith("**More**"):
                body = line.split("**")[-1]
                kol  = body.split("／")[0].replace(":", "").replace("：", "").strip(" 　*")
                if kol and not any(v in kol or kol in v for v in valid_names):
                    fake.append(kol)
        if fake:
            st.error(f"⚠️ データにない名前が含まれています: {', '.join(set(fake))} → 再実行してください")

        st.divider()
        st.subheader("④ 分析レポート")

        for section in [s.strip() for s in result.split("---") if s.strip()]:
            st.markdown(section)

            # 画像マッチング
            if images and ("**Good**" in section or "**More**" in section):
                matched, seen = [], set()
                for line in section.split("\n"):
                    if line.startswith("**Good**") or line.startswith("**More**"):
                        body = line.split("**")[-1]
                        kol  = body.split("／")[0].replace(":", "").replace("：", "").strip(" 　*")
                        if kol:
                            for n, d in match_images(images, kol):
                                if n not in seen:
                                    matched.append((n, d))
                                    seen.add(n)
                if matched:
                    cols = st.columns(min(len(matched), 4))
                    for i, (n, d) in enumerate(matched[:4]):
                        cols[i].image(d, caption=n, use_container_width=True)

            st.divider()

        with st.expander("📋 レポートをコピー"):
            st.code(result, language=None)

else:
    st.info("① インサイトシートをアップロードすると分析条件が表示されます。")
