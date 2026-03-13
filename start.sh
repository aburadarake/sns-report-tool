#!/bin/bash
# SNSレポート生成ツール 起動スクリプト
cd "$(dirname "$0")"
streamlit run app.py --server.port 8502
