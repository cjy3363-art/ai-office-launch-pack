#!/bin/bash
# AI 사무실 열기 (맥) — 더블클릭. 이 창을 닫으면 사무실이 꺼집니다.
# 처음 한 번 «열 수 없음»이 뜨면: 마우스 오른쪽 단추 → 열기. 실행 권한이 없으면 터미널에서 chmod +x 사무실_열기.command
cd "$(dirname "$0")"
python3 -X utf8 server.py
