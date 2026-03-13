#!/usr/bin/env python3
"""サンプルインサイトシートを生成するスクリプト"""
import pandas as pd

data = {
    "KOL名": ["丸の内OLの憂鬱", "まぃまぃ", "Romi"],
    "媒体": ["Instagram Feed", "Instagram Feed", "Instagram Feed"],
    "FW数": [283000, 314000, 240000],
    "ENG数": [622, 1159, 563],
    "ENG率（対FW数）": [0.22, 0.37, 0.26],
    "ENG率（対リーチ数）": [0.02, 0.04, 0.05],
    "リーチ数": [2836132, 2615023, 1343282],
    "リーチ率": [1002.17, 832.81, 559.70],
    "imp数": [4246955, 3786366, 2707454],
    "保存数": [173, 1131, 193],
    "保存率": [0.06, 0.37, 0.08],
    "コメント数": [2, 28, 4],
    "関連コメント数": [1, 11, 1],
    "関連率": [50.00, 39.29, 25.00],
    "HOOK内容": [
        "リポソームをHOOKに使用。成分訴求型",
        "KOL自身の言葉で訴求。広告感なし",
        "画像で機能を視覚的に説明"
    ],
}

df = pd.DataFrame(data)
output_path = "sample_insight.xlsx"
df.to_excel(output_path, index=False)
print(f"✅ サンプルファイルを作成しました: {output_path}")
print(df.to_string())
