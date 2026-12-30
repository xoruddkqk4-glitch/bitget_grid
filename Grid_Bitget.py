# -*- coding: utf-8 -*-
# =========================================================
#  비트겟 그리드 봇 — 수강생 배포용
# =========================================================
#  ※ 이 파일은 배포 버전입니다. (선생님 운영 서버본 기준)
#  ※ 이 봇은 LS증권을 쓰지 않습니다. 시세·주문 모두 비트겟에서 처리합니다.
#     따라서 LS 앱키(myLS_StockInfo.yaml)가 필요 없습니다.
#
#  [ 서버에 올릴 파일 ]
#   /var/autobot/bitget_grid 에 아래를 함께 올리세요.
#     - Grid_Bitget_배포용.py   ← 이 파일
#     - 공통모듈 폴더 안의 .py
#         · telegram_alert.py
#         · bitget_keys.py
#
#  [ 필요한 파이썬 패키지 ]
#     pip3 install ccxt pandas openpyxl tendo python-telegram-bot
#     ※ tendo 는 같은 봇이 두 번 실행되는 것을 막는 데 씁니다.
#
#  [ 사용 전 반드시 확인 ]
#   1) bitget_keys.py 에 본인 비트겟 API 키를 넣으세요.
#      비우면 봇이 시작 즉시 멈춥니다(주문 안 나감).
#         chmod 600 /var/autobot/bitget_gridbitget_keys.py
#   2) telegram_alert.py 에 본인 TOKEN / CHAT_ID 를 넣으세요.
#   3) 종목 : BTC/USDT:USDT (종목코드목록에서 변경 가능)
#   4) 차수별 매수금액 : 15 USDT (원본 100 USDT)
#      ※ BTC 최소 주문수량 0.0001개 ≈ 6.5 USDT 입니다.
#        이보다 작게 잡으면 주문이 거부됩니다.
#      ※ 차수가 최대 99개까지 있으므로 전부 채워지면
#        15 × 99 = 1,485 USDT 가 투입됩니다. 본인 규모에 맞게 조정하세요.
#   5) 이 봇은 '상주형' 입니다. 크론 1회 호출이 아니라 계속 떠 있습니다.
#         cd ~ && nohup python3 -u /var/autobot/bitget_gridGrid_Bitget_배포용.py \
#              >> /var/autobot/bitget_gridgrid_bitget.log 2>&1 &
#
#  [ ★ 하나의 계좌를 여러 봇이 함께 쓸 때 ]
#   비트겟은 계정·심볼당 포지션이 하나로 합쳐집니다(단방향).
#   이 봇은 '자기 엑셀' 을 유일한 원장으로 삼고, 매도는 reduceOnly 로
#   자기 엑셀 수량만 청산하므로 다른 봇 물량을 건드리지 않습니다.
#   ※ 포지션이 열려 있는데 엑셀을 지우면 봇이 기존 물량을 잊고
#     1차부터 새로 삽니다. 절대 지우지 마세요.
#
#  [ 면책 ]
#   레버리지 선물 + 물타기 그리드는 원금 전액 손실이 가능합니다.
#   투자 판단과 그 결과에 대한 책임은 사용자 본인에게 있습니다.
#   반드시 소액으로 충분히 검증한 뒤 사용하세요.
# =========================================================
r"""
================================================================================
 비트겟 그리드롱 자동매매 봇   |   Grid_Bitget.py
================================================================================

[무엇을 하는 봇인가]
--------------------------------------------------------------------------------
Bitget USDT 무기한선물에서 '그리드 롱' 전략을 실행합니다.

  - 1차 매수 후, 가격이 정해진 % 만큼 하락할 때마다 분할 매수 (차수 증가)
  - 각 차수는 자기 매수가 대비 목표 % 상승 시 그 차수만 개별 청산
  - 각 차수는 2단계 트레일링 매도: 1차 +1.0% 도달 후 하회 시 1.0% 보존 매도, 2차 +1.2%부터 고점 대비 -0.2% 트레일링 매도
  - 30분 내 서로 다른 차수 5개 매수 시 30분 매수 쿨링(재개 후 하이브리드: >A 즉시 / ≤A 저점 반등)
  - 3초마다 가격을 확인하는 상주 프로그램 (한 번 켜두면 24시간 실행)
  - 매수/매도 발생 시 텔레그램 알림, 모든 거래는 엑셀 파일에 기록

--------------------------------------------------------------------------------
[파일 위치]   ※ 모두 /var/autobot/bitget_grid 폴더 안에 있습니다
--------------------------------------------------------------------------------
  봇 파일       /var/autobot/bitget_grid/Grid_Bitget.py
  거래 기록     /var/autobot/bitget_grid/BTC-USDT_비트겟그리드_LONG폴.xlsx   (종목별로 자동 생성)
  에러 로그     /var/autobot/bitget_grid/bitget-grid-error.log
  청산 락 파일  /var/autobot/bitget_grid/.BTC_USDT_USDT_total_profit_target_reached.lock
  수익 baseline /var/autobot/bitget_grid/.SOXL_USDT_USDT_total_profit_baseline.json
  매수 쿨링 상태 /var/autobot/bitget_grid/.SOXL_USDT_USDT_buy_cooldown.json

--------------------------------------------------------------------------------
[시작하기 전에 할 일]
--------------------------------------------------------------------------------
  1) 비트겟 → 우상단 프로필 → API keys 에서 키 발급 (선물 거래 권한 필요)
  2) 아래 'API 키' 항목에 access / secret / password 입력
  3) 선물(Futures) 지갑에 USDT 가 있는지 확인
     ※ 현물 지갑에 있으면 주문이 나가지 않습니다. Transfer 로 옮기세요.
  4) '매매 종목 및 그리드 템플릿' 항목에서 종목과 차수별 금액 설정

--------------------------------------------------------------------------------
[실행 / 확인 / 정지]   ※ SSH 접속 후 아래 명령을 그대로 복사해서 사용
--------------------------------------------------------------------------------
  ● 실행 (백그라운드 - 터미널 창을 닫아도 계속 돌아갑니다)

      nohup python3 -u /var/autobot/bitget_grid/Grid_Bitget.py > /dev/null 2>> /var/autobot/bitget_grid/bitget-grid-error.log &

  ● 실행 중인지 확인 (결과가 한 줄이라도 나오면 실행 중)

      ps aux | grep Grid_Bitget | grep -v grep

  ● 에러 확인 (Ctrl + C 로 빠져나옴)

      tail -f /var/autobot/bitget_grid/bitget-grid-error.log

  ● 정지

      pkill -f Grid_Bitget.py

  ● 다시 실행 → 위 '실행' 명령을 그대로 다시 입력

--------------------------------------------------------------------------------
[그리드가 돌아가는 순서]
--------------------------------------------------------------------------------
  1차 매수 → 가격 -0.7% 하락 → 2차 매수 → 또 -0.7% 하락 → 3차 매수 ...
  각 차수는 1차 +1.0% 보존 트리거(하회 시 1.0% 매도), 2차 +1.2%부터 고점 대비 -0.2% 트레일링 청산.

  예) 1차를 100 USDT 매수 → 하락하여 2차 100 USDT 매수 (평단가 내려감)
      2차 수익률이 +1.1% 찍고 내려오면 1.0%에서 보존 매도, +1.5%까지 올랐다 밀리면 1.3%에서 청산

  급락 시(서로 다른 차수 5개 매수) 30분 매수 금지 후, 재개 시점 가격 A를 기준으로
  현재가 > A 이면 즉시 1차수, ≤ A 이면 저점 대비 매수간격만큼 반등 시 1차수만 이어갑니다.
  간격(-0.7%)과 금액은 GRID_TEMPLATE, 트레일/쿨링 수치는 하단 상수에서 바꿉니다.

--------------------------------------------------------------------------------
[봇은 엑셀로 기억합니다 - 매우 중요]
--------------------------------------------------------------------------------
  봇은 자기가 무엇을 얼마에 샀는지 오직 엑셀 파일로 기억합니다.

  - 봇이 꺼졌다 켜져도 엑셀만 있으면 이어서 매매합니다.
  - 포지션이 열려 있는 상태에서 엑셀을 지우면 봇이 기존 물량을 잊어버립니다.
    → 거래소에는 포지션이 남아 있는데 봇은 1차부터 새로 매수 (매우 위험)
  - 엑셀은 반드시 '미청산 차수 0개' 일 때만 지우거나 옮기세요.

--------------------------------------------------------------------------------
[총 수익 목표 자동 청산]
--------------------------------------------------------------------------------
  TOTAL_PROFIT_TARGET_ENABLE = True 일 때만 작동합니다.
  판정: (미실현 + 엑셀 누적실현) - baseline ≥ 목표 USDT 이면 전 차수 청산.
  RESTART 시 청산 직후 누적실현을 새 baseline으로 저장 → 다음 사이클은 +목표만큼만 다시 모읍니다.

  청산 후 동작은 TOTAL_PROFIT_AFTER_LIQUIDATION 으로 정합니다.

      "STOP"      청산 후 봇 종료          + 락 파일 생성
      "PAUSE"     봇은 살아있고 매수만 정지  + 락 파일 생성
      "RESTART"   즉시 1차부터 다시 시작    + baseline 갱신 (락 없음)

  락 파일이 있으면 봇을 다시 켜도 매수하지 않습니다. 새로 시작하려면
  아래 두 가지를 순서대로 하세요.

      1) 엑셀을 다른 이름으로 옮기기 (누적 수익이 0부터 다시 쌓이도록)
         mv /var/autobot/bitget_grid/BTC-USDT_비트겟그리드_LONG폴.xlsx /var/autobot/bitget_grid/백업_1차.xlsx

      2) 락 파일 삭제
         rm /var/autobot/bitget_grid/.*_total_profit_target_reached.lock

  ※ RESTART는 baseline으로 사이클을 리셋하므로, 엑셀을 안 옮겨도
     같은 누적실현으로 즉시 재청산되지 않습니다.
  ※ 엑셀을 옮기지 않고 락만 지우면, 누적 수익이 그대로 남아 있어
     다음 순간 목표 달성으로 판단하고 곧바로 다시 락이 걸립니다.

--------------------------------------------------------------------------------
[문제가 생겼을 때 확인 순서]
--------------------------------------------------------------------------------
  1. 봇이 살아있나?          ps aux | grep Grid_Bitget | grep -v grep
  2. 에러가 있나?            tail -n 50 /var/autobot/bitget_grid/bitget-grid-error.log
  3. 텔레그램 알림이 오나?    10분마다 생존 알림 도착 (끊기면 봇 사망 의심)
  4. 선물 지갑에 USDT 있나?   현물 지갑에 있으면 주문이 나가지 않습니다
  5. 락 파일이 걸려있나?      ls -la /var/autobot/bitget_grid/*.lock

  자주 나오는 상황
  - "이미 실행 중" 메시지    → 봇이 두 개 뜨지 않도록 막은 것. 정상입니다.
  - 매수가 안 들어감         → 락 파일 / 매수 쿨링 / 선물 지갑 잔고 / 최소 주문 수량 확인
  - 주문 수량 오류           → 차수별 매수금액이 거래소 최소 주문 금액보다 작은 경우

--------------------------------------------------------------------------------
[주의]
--------------------------------------------------------------------------------
  - 선물·레버리지 거래는 큰 손실 위험을 동반하며 모든 책임은 본인에게 있습니다.
  - 반드시 소액으로 충분히 테스트한 뒤 금액을 늘리세요.
  - API 키는 절대 외부에 공유하지 마세요. 출금 권한은 부여하지 않는 것이 안전합니다.

================================================================================
"""

import sys
import os
import time
import signal
import json
import math
import logging
from datetime import datetime, timedelta, timezone
from decimal import Decimal, ROUND_DOWN
import copy
from typing import Dict, Any, Tuple, Optional, List

import ccxt
import pandas as pd
try:
    from tendo import singleton
except ImportError:
    singleton = None

import telegram_alert  # 사용자 정의 모듈: SendMessage(text: str) 제공

# 서버 OS 시간대(UTC 등)와 무관하게 엑셀·쿨링·텔레그램은 서울 시각을 쓴다.
# 일일 정산(_kst_now)과 거래 시각이 어긋나면 정산 구간이 9시간 밀린다.
KST = timezone(timedelta(hours=9))

# [구글 시트 연동 로거 추가]
from sheets_logger import SheetsLogger
sheet_logger = SheetsLogger(
    # webhook_url / auth_token 은 환경변수 GSHEET_WEBHOOK_URL / GSHEET_AUTH_TOKEN 에서 읽습니다 (소스에 하드코딩 금지)
    strategy_name="그리드",
    exchange="Bitget"
)

def 지금() -> datetime:
    """서울(KST) 기준 naive datetime."""
    return datetime.now(KST).replace(tzinfo=None)


# ===============================
# 싱글톤: 봇이 두 개 실행되는 것을 막습니다
# ===============================
# 실수로 실행 명령을 두 번 입력해도, 이미 돌고 있으면 새로 뜬 쪽이 바로 종료됩니다.
# 봇이 두 개 돌면 같은 종목을 중복 매매하게 되므로 반드시 필요한 안전장치입니다.
if singleton is not None:
    try:
        logging.getLogger("tendo.singleton").setLevel(logging.CRITICAL)
        me = singleton.SingleInstance()
    except singleton.SingleInstanceException:
        # 크론탭 매분 실행 시 로그 파일 비대화 방지를 위해 무음(Silent) 종료
        sys.exit(0)


# ===============================
# ⚠️ API 키 (실제 값으로 교체)
# ===============================
#   키는 bitget_keys.py 에서 읽는다. 이 파일에는 키를 두지 않는다.
#   bitget_keys.py 를 이 파일과 같은 폴더(/var/autobot/bitget_grid)에 두세요.
try:
    from bitget_keys import BITGET_API_KEY, BITGET_SECRET, BITGET_PASSPHRASE
except ImportError:
    BITGET_API_KEY = "여기에_API_KEY"
    BITGET_SECRET = "여기에_SECRET"
    BITGET_PASSPHRASE = "여기에_PASSPHRASE"

access = BITGET_API_KEY.strip()
secret = BITGET_SECRET.strip()
password = BITGET_PASSPHRASE.strip()

if not access or access.startswith('여기에_'):
    raise SystemExit('비트겟 API 키가 설정되지 않았습니다. bitget_keys.py 를 확인하세요.')


# ===============================
# 거래소 연결 (Bitget USDT 무기한)
# ===============================
bitgetX = ccxt.bitget({
    "apiKey": access,
    "secret": secret,
    "password": password,
    "enableRateLimit": True,             # ccxt 자체 rate limit 활성화 (안전)
    "options": {"defaultType": "swap"},  # USDT 무기한선물 모드
})

# 마켓 메타데이터 로드 (수량 정밀도, 최소 주문 단위 등)
try:
    bitgetX.load_markets()
except Exception as e:
    print(f"[거래소 메타 로드 실패] {e}")


# ===============================
# 📌 실시간 폴링 설정
# ===============================

# 📌 POLL_INTERVAL = 1
# - 봇이 가격을 조회하고 매수/매도 조건을 체크하는 주기 (초 단위)
# - 1초 설정: 엑셀 메모리 캐시(_excel_memory_cache) 적용으로 EC2 CPU/디스크 부하 없이 고속 폴링
# - 1초 미만: rate limit 위험 + 다른 봇과 자원 경합
# - 5초 이상: 그리드 봇 의미 약화 (체결 기회 놓침)
POLL_INTERVAL = 1

# 📌 HEARTBEAT_INTERVAL = 600
# - 봇이 살아있다는 신호를 텔레그램으로 보내는 주기 (초 단위)
# - 600초 = 10분마다 1회 발송
# - 이 알림이 끊기면 봇 사망/네트워크 문제로 인지 가능
# - 너무 짧으면 텔레그램 스팸, 너무 길면 사망 인지 지연
HEARTBEAT_INTERVAL = 86400

# 📌 ERROR_BACKOFF_BASE = 5
# - 메인 루프에서 예외 발생 시 첫 번째 재시도 대기 시간 (초)
# - 이후 5 → 10 → 20 → 40 → 60(최대) 지수 증가 (백오프 전략)
ERROR_BACKOFF_BASE = 5

# 📌 ERROR_BACKOFF_MAX = 60
# - 백오프 최대 대기 시간 (초)
# - 연속 에러가 많아도 1분 이상은 대기하지 않음
ERROR_BACKOFF_MAX = 60

# 📌 RATE_LIMIT_BACKOFF = 30
# - Bitget API rate limit에 걸렸을 때 대기 시간 (초)
# - 30초 권장 (대부분의 거래소는 1분 단위로 rate limit 리셋)
RATE_LIMIT_BACKOFF = 30

# --- 콘솔/로그 실시간 모니터링 설정 ---

# 📌 PRICE_LOG_INTERVAL = 10
# - 현재가를 콘솔/로그에 출력하는 주기 (폴링 횟수 단위)
# - 10 = POLL_INTERVAL(3초) × 10 = 30초마다 1줄 출력
# - 1로 두면 매 폴링(3초)마다 출력 → 빠른 모니터링 가능, 단 로그 파일이 빠르게 커짐
# - 20으로 두면 60초마다 1줄 → 로그 절약
# - 출력 예: 📊 [09:23:42] 폴링#20 | Q=0.073180
# - 실시간 확인: $ tail -f /var/autobot/bitget_grid/bitget-grid.log
PRICE_LOG_INTERVAL = 120

# 📌 PRICE_LOG_DECIMALS = 6
# - 가격 출력 시 표시할 소수점 자릿수
# - 저가 알트코인(0.0001 단위) → 6~8 권장
# - BTC/ETH 같은 고가 코인 → 2~4면 충분
PRICE_LOG_DECIMALS = 6


# --- 실제 체결가 조회 설정 ---

# 📌 FILL_FETCH_RETRIES = 3
# - 시장가 주문 후 fetch_order로 평균체결가를 조회할 때 최대 재시도 횟수
# - Bitget는 보통 즉시 체결되지만, 네트워크 지연 등으로 즉시 조회 시 'open'일 수 있음
# - 너무 크면 봇 응답성 저하, 너무 작으면 fallback(현재가) 빈도 증가
FILL_FETCH_RETRIES = 3

# 📌 FILL_FETCH_DELAY = 0.5
# - fetch_order 재시도 간 대기 시간 (초)
# - 0.3~1.0 권장 (너무 짧으면 미체결 상태 반복, 너무 길면 봇 폴링 지연)
FILL_FETCH_DELAY = 0.5


# --- 총 수익 목표 자동 청산 설정 ⭐ (사용자 설정 핵심 영역) ---
# 이 설정으로 "특정 USDT 금액에 도달하면 모든 차수 자동 청산" 기능을 제어합니다.
# 자세한 동작 설명은 파일 상단 docstring의 [🎯 총 수익 목표 자동 청산] 섹션 참고.

# 📌 TOTAL_PROFIT_TARGET_ENABLE = True
# - True : 총 수익 목표 도달 시 전체 청산 기능 활성화
# - False: 기능 비활성화 → 그리드 봇만 무한 반복
# - 기본값을 False로 두면 기존 봇과 동일하게 동작
TOTAL_PROFIT_TARGET_ENABLE = True

# 📌 TOTAL_PROFIT_TARGET_USDT = 5.0
# - 목표 사이클 수익금 (USDT 단위)
# - 판정: (미실현 + 엑셀 누적실현) - baseline ≥ 이 값 이면 전체 청산
# - RESTART 후 baseline이 갱신되므로, 매 사이클마다 목표만큼 새로 모아야 함
TOTAL_PROFIT_TARGET_USDT = 150.0

# 📌 TOTAL_PROFIT_AFTER_LIQUIDATION = "STOP"
# - 전체 청산 후 봇 동작 모드 (3가지 중 하나):
#   "STOP"    : 봇 자체 종료 (가장 안전, 추천)
#               + 락 파일 유지 → 크론탭이 봇 부활시켜도 매수 안 함
#               + 완전 정지 원하면 크론탭도 주석 처리하는 게 좋음
#   "PAUSE"   : 봇은 계속 살아있되 매매만 정지 (관망 모드)
#               + 가격 출력 + 텔레그램 하트비트는 계속
#               + 락 파일 수동 해제 시 매매 재개
#   "RESTART" : 청산 직후 baseline=청산후 누적실현 저장 → 다음 폴링부터 1차 재시작
#               ⚠️ 시장이 계속 우상향이면 무한 익절 가능, 하락 시 누적 손실 주의
TOTAL_PROFIT_AFTER_LIQUIDATION = "RESTART"

# 📌 PROFIT_SOURCE = "EXCHANGE"
# - 미실현 손익을 어디서 가져올지 결정:
#   "EXCHANGE" : 거래소 fetch_positions의 unrealizedPnl 사용 (정확, 권장)
#   "EXCEL"    : 엑셀 매수가 + 현재가로 자체 계산 (단순, API 호출 절약)
# - EXCHANGE 사용 시 fetch_positions 실패하면 자동으로 EXCEL fallback
PROFIT_SOURCE = "EXCEL"

# 📌 TOTAL_PROFIT_CHECK_INTERVAL = 5
# - 총 수익 목표를 체크하는 주기 (폴링 횟수 단위)
# - 5 = 매 5폴링(15초)마다 1회 체크 → 폴링 부담 최소화
# - 1 = 매 폴링(3초)마다 체크 → 빠른 반응
# - 너무 크면 목표 도달 후 청산 지연 발생 가능
TOTAL_PROFIT_CHECK_INTERVAL = 5

# 📌 TOTAL_PROFIT_LOG_INTERVAL = 120
# - 현재 총 수익을 콘솔/로그에 출력하는 주기 (폴링 횟수 단위)
# - 120 = 매 120폴링(120초=2분)마다 1회 출력 → 디버깅/모니터링용 (PRICE_LOG_INTERVAL과 동일 주기)
# - 출력 예: 💰 [총수익] 사이클=+4.68 (미실현=+1.23 + 누적=+53.45 - baseline=+50.00) (목표 50.0)
# - 0 으로 두면 출력 안 함
TOTAL_PROFIT_LOG_INTERVAL = 120


# --- 3-State Switching Engine (1시간봉 5MA 추세 라이딩) 설정 ⭐ ---
# 📌 TREND_RIDING_ENABLE = True
# - True : 1시간봉 5선 상승 & 안착 시 매도 정지(포지션 100% 홀딩) & 1시간봉 5선 -0.5% 이탈 시 매도 재개
# - False: 기능 비활성화 → 기존 그리드 매매만 수행
TREND_RIDING_ENABLE = True

# 📌 이동평균 계산 기준 캔들 및 기간
# - 진입 및 해제 모두 1시간봉(1h) 5MA 단독 기준 사용 (상위봉 후행성으로 인한 매매 지연 방지)
MA_TIMEFRAME_1D = "1d"
MA_TIMEFRAME_4H = "4h"
MA_TIMEFRAME_1H = "1h"
MA_TIMEFRAME = MA_TIMEFRAME_1H  # 기본 기준 타임프레임: 1시간봉(1h)
MA_PERIOD = 5

# 📌 추세 종료(지지선 이탈) 판정 버퍼 (%)
# - 0.5% 이탈 기준: 현재가 < 1시간봉 5MA * (1 - 0.005) = 5MA * 0.995
TREND_EXIT_BUFFER_PCT = 0.5

# 📌 fetch_ohlcv 거래소 호출 캐싱 주기 (초 단위, API Rate Limit 방어)
MA_CACHE_SECONDS = 30       # 일봉 캐시 30초
MA_4H_CACHE_SECONDS = 15    # 4시간봉 캐시 15초
MA_1H_CACHE_SECONDS = 15    # 1시간봉 캐시 15초

# 📌 TREND_RIDING_SELL_MODE = "PROFIT_RATIO"
# - 추세 라이딩(상태 2) 중 매도 허용 범위 및 보존선 상향 방식을 결정합니다.
# - "PROFIT_RATIO" (기본값/권장 — 수익 비례 보존선):
#     고점이 +RIDING_PROFIT_LOCK_ACTIVATE_PCT(1.5%) 이상 도달 시
#     매도 기준선을 max(TRAIL_STAGE1_PCT, 최고수익률 * RIDING_PROFIT_LOCK_RATIO)로 연속 상향 잠금.
#     (1.5% 미만 구간은 기본 +1.0% 보존선 유지)
# - "STEP_LOCK" (계단식 순차 상향):
#     고점이 (k * RIDING_STEP_UNIT_PCT + RIDING_STEP_BUFFER_PCT)% 이상 도달할 때마다
#     매도 기준선을 (k * RIDING_STEP_UNIT_PCT)%로 계단식 상향 잠금 (미달 시 +1.0% 유지).
# - "STAGE1_ONLY":
#     우상향 중인 차수는 홀딩하되, 수익률이 +TRAIL_STAGE1_PCT(1.0%) 이상 도달 후
#     그 이하로 반락하는 차수만 고정 '이익 보존 매도' 실행.
# - "OFF":
#     상승 추세 라이딩 중에는 매도 100% 전면 금지 (1.0% 이하로 내려가도 홀딩 유지).
#     추세 라이딩이 종료되면 TREND_RIDING_EXIT_SELL_MODE 설정에 따라 해당 시점 기준으로 매도 여부를 확인합니다.
# - "ALL":
#     1단계(1.0% 보존선) 및 2단계(1.2% 이상 도달 후 고점 대비 -0.2%p 하락) 모두 매도 허용.
TREND_RIDING_SELL_MODE = "PROFIT_RATIO"  # "PROFIT_RATIO" | "STEP_LOCK" | "STAGE1_ONLY" | "ALL" | "OFF"

# --- 추세 라이딩 동적 보존 매도선 세부 설정 ---
# [1] PROFIT_RATIO (수익 비례 보존식)
RIDING_PROFIT_LOCK_ACTIVATE_PCT = 1.5    # 고점 +1.5% 이상 도달 시 수익 비례 보존선 가동
RIDING_PROFIT_LOCK_RATIO = 0.70          # 최고수익률의 70% 수준을 보존 매도선으로 잠금 (예: +7.27% → +5.09%)

# [2] STEP_LOCK (계단식 순차 상향 — TREND_RIDING_SELL_MODE = "STEP_LOCK" 전환 시 적용)
# 예: 단위 2.0%, 버퍼 0.4%p → +2.4% 도달 시 2.0% 잠금, +4.4% 도달 시 4.0% 잠금, +6.4% 도달 시 6.0% 잠금
RIDING_STEP_UNIT_PCT = 2.0               # 계단 단위 (%)
RIDING_STEP_BUFFER_PCT = 0.4             # 계단 안착 버퍼 (%p)

# 📌 TREND_RIDING_EXIT_SELL_MODE = "IMMEDIATE"
# - 추세 라이딩 종료(5MA -0.5% 동시 이탈) 시점에 보유 차수들의 매도 처리 방식을 결정합니다.
# - "TRAILING":
#     종료 시점의 수익률을 새로운 고점(최고수익률) 기준으로 재설정한 뒤 2단계 트레일링 적용:
#       · +1.2%(TRAIL_STAGE2_PCT) 이상: 2단계 트레일링 활성화 (고점 대비 -0.2% 하락 시 매도, 추가 상승 시 고점 갱신)
#       · +1.0% ~ +1.2% 미만: 1단계 보존선(+1.0%) 활성화 (+1.0% 이하 하회 시 매도, +1.2% 돌파 시 2단계 전환)
#       · +1.0% 미만: 이전 고점 기록 초기화 후 홀딩 (추후 +1.0% 도달 시 트레일링 작동)
# - "IMMEDIATE" (기본값/권장 — 추세 이탈 확정 시 추가 하락으로 인한 이익 반납 방지):
#     종료 시점에 수익률이 +1.0%(TRAIL_STAGE1_PCT) 이상인 차수는 즉시 시장가 익절 매도하고,
#     +1.0% 미만인 차수는 이전 고점 기록을 초기화한 뒤 일반 트레일링으로 전환.
TREND_RIDING_EXIT_SELL_MODE = "IMMEDIATE"  # "TRAILING" | "IMMEDIATE"


# --- 트레일링 매도 설정 (2단계 하이브리드) ---
# 📌 TRAILING_ENABLE = True
# - True : 2단계 하이브리드 트레일링 스탑 적용
#          1단계: +TRAIL_STAGE1_PCT 도달 후 하회 시 최소 이익 보존 매도
#          2단계: +TRAIL_STAGE2_PCT 도달 후 고점 대비 -TRAIL_DISTANCE_PCT 하락 시 매도
# - False: GRID_TEMPLATE 매도간격 고정 목표가 매도 (기존 방식)
TRAILING_ENABLE = True

# 📌 TRAIL_STAGE1_PCT = 1.0
# - 1차 트리거(최소 이익 보존선, %): +1.0% 도달 후 1.0% 이하로 내려가면 익절
TRAIL_STAGE1_PCT = 1.0

# 📌 TRAIL_STAGE2_PCT = 1.2
# - 2차 트리거(다이내믹 트레일링 시작 기준, %): +1.2% 도달 시 고점 추적 시작
TRAIL_STAGE2_PCT = 1.2
TRAIL_ACTIVATE_PCT = TRAIL_STAGE2_PCT  # 하위 호환용 별칭

# 📌 TRAIL_DISTANCE_PCT = 0.2
# - 고점 대비 하락폭(%) — 2단계 진입 후 이만큼 빠지면 해당 차수 청산 (예: 고점 1.5% → 매도선 1.3%)
TRAIL_DISTANCE_PCT = 0.2

# --- 매도 안전장치 (2026-12-30 SOXL 호가공백 사고 대응) ---
# 📌 MIN_SELL_PROFIT_PCT = 0.2
# - 트레일링/라이딩 보존 매도 시 '현재 수익률'의 최소 하한(%).
# - 순간 급등 틱으로 고점이 갱신된 직후 가격이 매수가 아래로 떨어져도
#   본전(+왕복 수수료) 미만에서는 매도하지 않고 계속 보유합니다. (고점 기록은 유지)
# - 왕복 수수료(약 0.08%)보다 커야 의미가 있음. 0 이하로 두면 가드 비활성.
MIN_SELL_PROFIT_PCT = 0.2

# 📌 SPIKE_TICK_PCT = 5.0
# - 직전 정상 폴링가 대비 ±이 값(%)을 넘게 튄 틱은 '이상 틱'으로 보고
#   해당 틱에서는 최고수익률(고점) 갱신과 트레일링/보존 매도 판정을 보류합니다.
# - 0 이하로 두면 비활성. (매수 로직에는 적용하지 않음)
SPIKE_TICK_PCT = 5.0

# 📌 SPIKE_CONFIRM_TICKS = 3
# - 이상 틱 이후 새 가격대가 연속 N회 폴링 유지되면 정상 시세로 인정(기준가 갱신)
SPIKE_CONFIRM_TICKS = 3

# 📌 SELL_ORDER_MODE = "LIMIT_IOC"
# - 그리드 익절 매도(매도실행) 주문 방식
#   "LIMIT_IOC" : 지정가 IOC (현재가 × (1 - MAX_SELL_SLIPPAGE_PCT%) 이상에서만 체결, 남는 수량 즉시 취소)
#   "MARKET"    : 기존 시장가
# - 총수익 전체청산 / 구제상계 / 공백복원 / 수동매도는 반드시 체결돼야 하므로 항상 시장가 유지
SELL_ORDER_MODE = "LIMIT_IOC"

# 📌 MAX_SELL_SLIPPAGE_PCT = 0.5
# - LIMIT_IOC 지정가 = max(현재가 × (1 - 0.5%), 매수가 × (1 + MIN_SELL_PROFIT_PCT%))
MAX_SELL_SLIPPAGE_PCT = 0.5


# --- 매수 쿨링타임 설정 ---
# 📌 BUY_COOLDOWN_ENABLE = True
# - True : 짧은 시간에 다수 차수 매수 시 매수 일시 정지
#          + 재개 후 하이브리드 rebase
#            · 현재가 > A(해제시 가격) → 즉시 다음 차수 1회
#            · 현재가 ≤ A → 저점 트레일, 저점 대비 |매수간격|% 반등 시 1회
BUY_COOLDOWN_ENABLE = True

# 📌 BUY_COOLDOWN_WINDOW_SEC = 600
# - 매수 횟수 집계 구간 (초) — 10분
BUY_COOLDOWN_WINDOW_SEC = 2400

# 📌 BUY_COOLDOWN_BUY_COUNT = 5
# - 위 구간 내 '서로 다른 차수' 매수가 이 값 이상이면 쿨링 발동
# - 동일 차수 반복 매수는 1회로만 집계
BUY_COOLDOWN_BUY_COUNT = 5

# 📌 BUY_COOLDOWN_PAUSE_SEC = 1800
# - 쿨링 동안 매수 금지 시간 (초) — 30분 (매도는 계속)
BUY_COOLDOWN_PAUSE_SEC = 3600


# --- 쿨링 공백 복원 롤다운 그리드 설정 (v2.6 자금 충분 시 조건부 손절 스킵 탑재) ---
# 📌 GAP_RECONSTRUCTION_ENABLE = True
# - True : 쿨링 해제 후 Rebase 첫 매수 체결(또는 증거금 고갈 시 비상 선손절) 시,
#          직전 차수와의 공백을 계산하여 공백 예약 매수 그물망 배치 및 조건부 손절
# - False: 기능 비활성화 (기존 하이브리드 Rebase 방식만 유지)
GAP_RECONSTRUCTION_ENABLE = True

# 📌 GAP_CUT_MODE = "NO_CUT_WITH_DUMMY"
# - "NO_CUT_WITH_DUMMY" (기본/권장):
#     공백 복원 및 비상 Rebase 시 상위 차수 강제 손절을 전면 금지(0건)하고 기존 보유 차수를 100% 보존합니다.
#     가용 잔고(반등 중 익절로 회수된 현금 포함) 한도 내에서만 실제 시장가 매수를 체결하고,
#     실제 주문 시 잔고가 부족한 공백 예약/하락/Rebase 차수만 더미 매수로 자동 전환합니다.
# - "AUTO_BY_FUNDS":
#     공백 복원 예약 매수를 채울 가용 USDT 잔고가 충분하면 상위 차수 강제 손절을 건너뛰고(0개 손절),
#     가용 잔고가 부족할 때만 상위 차수를 손절하여 매수 증거금/슬롯을 확보합니다.
# - "ALWAYS":
#     기존 방식. 보유 잔고와 무관하게 무조건 상위 차수를 강제 손절하고 바닥으로 슬롯을 롤다운합니다.
# - "NEVER":
#     어떠한 경우에도 상위 차수를 손절하지 않습니다. (잔고 부족 시 더미 매수로 전환)
GAP_CUT_MODE = "NO_CUT_WITH_DUMMY"

# 📌 GAP_CUT_FUNDS_BUFFER_RATIO = 1.0
# - AUTO_BY_FUNDS 모드 판정 시 필요 가용자금 배수 (기본값: 1.0 = 100%)
# - 필요 가용자금 = (복원 계획 차수 K * 차수별 매수금액) * GAP_CUT_FUNDS_BUFFER_RATIO
GAP_CUT_FUNDS_BUFFER_RATIO = 1.0

# 📌 MAX_GAP_CUT_LEVELS = 10
# - 1회 공백 복원 시 최대 손절(또는 복원) 차수 캡 제한 (기본값: 10개)
# - 아무리 공백이 커도 1회에 최대 10개까지만 손절/복원하여 계좌 충격 완화
MAX_GAP_CUT_LEVELS = 10

# 📌 GAP_MERGE_PREV_ORDERS = False
# - False (권장): 공백 복원 중첩 시 이전 윗구간 미소진 예약(prev_rem_count)을 합산하지 않고
#                 직전 최하위 보유가(P_prev)를 천장으로 고정해 현재 실제 공백(K_new)만 복원.
#                 (기존 보유 가격대 중복 매수 및 중간 결번 원천 차단, [보완 1/3] 자동 종료 가드 정상화)
# - True        : 기존 방식 (이전 미소진 예약 합산 + 상단 천장 max(P_prev, prev_P_prev) 유지)
GAP_MERGE_PREV_ORDERS = False


# --- 더미(가상) 매수/매도 알림 모드 스위치 ---
# 📌 DUMMY_SELL_ALERT_MODE = "EACH"
# - "EACH" : 더미 차수별 목표가 도달 시마다 가상 매수 & 가상 매도 발송 (검증/테스트용)
# - "OFF"  : 더미 매도 알림 끔 (조용히 침묵하며 실제 포지션 청산만 대기, 안정 운영용)
# - "ONCE" : 최저 바닥 차수 첫 반등 시 1회만 요약 알림 발송
DUMMY_SELL_ALERT_MODE = "EACH"


# --- 타 전략(떨사오팔) 공용 계좌 유보금 보호 설정 ---
# 📌 EXTERNAL_RESERVE_ENABLE = True
# - True : 떨사오팔 엑셀 '투자금' 시트 × 조건부 배수(일반 1.0x / 40일 고점 대비 -40% 시 1.5x) × 1.10(10% 버퍼) 유보.
#          (계좌 가용잔고 - 유보금 < 이번 차수 매수금액 이면 실주문 대신 더미 매수로 자동 전환)
# - False: 기능 비활성화 (1줄 즉시 롤백용)
EXTERNAL_RESERVE_ENABLE = True
EXTERNAL_RESERVE_EXCEL_PATH = "/var/autobot/bitget_Ejftkdhvkf/비트겟떨사오팔_매매기록.xlsx"
EXTERNAL_RESERVE_SHEET_NAME = "투자금"
EXTERNAL_RESERVE_STOCK_CODES = ["SOXL"]           # 대소문자 무시 매칭, 복수 종목 확장 시 합산
EXTERNAL_RESERVE_BUFFER_RATIO = 1.10              # 안전 버퍼 +10%
EXTERNAL_RESERVE_HIGH_DROP_LOOKBACK_DAYS = 40     # 40거래일(평일 기준) 고점 조회 기간
EXTERNAL_RESERVE_HIGH_DROP_FETCH_LIMIT = 60       # 주말 포함 60일봉 조회 → 최근 40평일 추출
EXTERNAL_RESERVE_HIGH_DROP_THRESHOLD = 0.40       # 40일 고점 대비 -40% 이상 시 1.5배 (LS-Bitget 미세 괴리 보수화 시 0.38~0.39 조정 가능)
EXTERNAL_RESERVE_HIGH_DROP_MULTIPLIER = 1.5       # 대폭락 구간 증액 배수 (일반 구간 1.0)
EXTERNAL_RESERVE_HIGH_DROP_CACHE_SEC = 300        # 40일 고점 OHLCV 캐시 유지 시간(초, 5분)
EXTERNAL_RESERVE_LOG_THROTTLE_SEC = 60            # 조회 실패 시 콘솔 스킵 로그 출력 간격(초)
EXTERNAL_RESERVE_ALERT_AFTER_SEC = 300            # 연속 실패 지속 시 텔레그램 경고 발송 임계 시간(초)


# =========================================================
# 🛟 D 전략: 구제 적립금 상계 청산 (Grid Top Trimming v1.2)
# =========================================================
OFFSET_RESCUE_ENABLE = True                  # D 전략 활성화 스위치
OFFSET_TRIM_MODE = "HYBRID_PARTIAL"          # "HYBRID_PARTIAL" (부분+전량) | "FULL_ONLY" (전량 전용)
OFFSET_TARGET_LOSS_PCT = -50.0               # 구제 대상 손실 괴리율 단독 기준 (%)
OFFSET_PROFIT_SAVE_RATIO = 0.5               # 구제 대상 존재 시 하단 익절 순수익 적립 비율 (0.5 = 50%)
OFFSET_INCLUDE_MANUAL_SELL = True            # 라이딩 수동 익절 수익도 적립 반영 여부
OFFSET_PAUSE_IN_TREND_RIDING = True          # 1시간봉 5MA 추세 라이딩 중 소각 보류 여부 (5-A)
OFFSET_PAUSE_WHEN_GAP_PENDING = True         # 공백 복원 예약 대기 중 전량 완판+시프트만 보류 (PARTIAL 허용)
MIN_OFFSET_ORDER_USDT = 10.0                 # 부분 상계 최소 주문 평가금액 (USDT)
MIN_REMAINING_DUST_USDT = 6.0                # 부분 상계 후 최소 잔여 평가금액 (USDT, 더스트 방어)
MIN_OFFSET_FULL_ORDER_USDT = 6.0             # 전량 완판 최소 주문 평가금액 (USDT)
OFFSET_MAX_TRIMS_PER_POLL = 1                # 1회 폴링 당 최대 상계 청산 실행 횟수
OFFSET_EMPTY_REENTRY_COOLDOWN_SEC = 0        # 상계 소각으로 미청산 0개 도달 시 1차 재진입 대기(초)
OFFSET_RESET_POOL_WHEN_NO_TARGET = True      # 구제 대상 0개 시 잔여 적립금 즉시 0원 초기화 (안 A)
OFFSET_RESET_POOL_ON_CYCLE_CLEAR = True      # 총수익 전체 청산 후 잔여 적립금 초기화 여부 (True = 0원 초기화, 안 C)


# ===============================
# 📌 매매 전략 설정
# ===============================

# 📌 즉시매수허용 = True
# - True : 1차 매수 시 RSI 조건을 무시하고 즉시 매수 가능
# - False : 1차 매수 시 반드시 RSI_THRESHOLD 이하일 때만 매수
즉시매수허용 = True

# 📌 RSI_TIMEFRAME = "5m"
# - RSI 계산 시 사용할 차트 주기
# - 가능 값: "1m", "3m", "5m", "15m", "1h", "4h", "1d" 등
RSI_TIMEFRAME = "5m"

# 📌 RSI_PERIOD = 14
# - RSI 계산에 사용되는 기간 (봉 개수)
# - 14가 표준. 작을수록 민감, 클수록 둔감
RSI_PERIOD = 14

# 📌 RSI_THRESHOLD = 30.0
# - RSI가 이 값 이하일 때 '과매도'로 판단하여 1차 매수 트리거
# - 즉시매수허용 = False일 때만 작동
RSI_THRESHOLD = 30.0

# 📌 재진입여부 = True
# - 1차 청산 후 같은 종목에 다시 1차 매수를 넣을지 여부
# - True 로 두고 사용하세요 (그리드를 계속 반복)
# - False 기능은 아직 구현되지 않았습니다. 한 사이클만 돌리고 멈추려면
#   아래 '총 수익 목표 자동 청산' 의 STOP / PAUSE 를 사용하세요.
재진입여부 = True

# 📌 THREE_YIN_CANDLE_TIMEFRAME = "5m"
# - 3연속 음봉 조건 체크 시 사용할 차트 주기
THREE_YIN_CANDLE_TIMEFRAME = "5m"

# 📌 THREE_YIN_CANDLE_APPLY_LEVELS = []
# - 특정 차수에서만 '3연속 음봉 조건'을 추가로 적용하도록 지정
# - 예: [2, 4] → 2차/4차 매수 시 가격조건 + 3음봉조건 병합
# - 빈 리스트 [] : 모든 차수 가격조건만 사용
THREE_YIN_CANDLE_APPLY_LEVELS = []

# 📌 THREE_YIN_CANDLE_CONDITION_TYPE = "AND"
# - 가격조건과 3음봉 조건을 병합하는 방식
# - "AND" : 둘 다 만족해야 매수 (보수적)
# - "OR"  : 둘 중 하나만 만족해도 매수 (공격적)
THREE_YIN_CANDLE_CONDITION_TYPE = "AND"

# 📌 음봉전용차수 = []
# - 가격조건을 무시하고 오직 '3연속 음봉'만으로 매수 결정하는 차수
# - 예: [5, 7] → 5차/7차 매수 시 가격 무관, 3음봉만 체크
음봉전용차수 = []


# ===============================
# 📌 매매 종목 및 그리드 템플릿
# ===============================

# 📌 종목코드목록
# - 거래할 심볼 리스트 (Bitget 무기한선물 형식)
# - 여러 종목 동시 매매 시 메모리/API 호출 부담 증가
# 종목코드목록 = [
#     "BTC/USDT:USDT", "SOXL/USDT:USDT"
# ]

종목코드목록 = [
    "SOXL/USDT:USDT"
]


# 📌 GRID_TEMPLATE
# - 차수별 매수/매도 간격(%) 및 매수금액(USDT) 정의
# - 매수간격: 직전 차수 매수가 대비 % (음수 = 하락 시 매수)
# - 매도간격: 본인 차수 매수가 대비 % (양수 = 상승 시 매도)
# - 매수금액: 차수별 USDT 투입액
# - 차수가 깊어질수록 간격/금액을 키워 평균단가를 빠르게 낮추는 전략
GRID_TEMPLATE: Dict[int, Dict[str, Any]] = {
    1: {"매수간격": 0.0, "매도간격": 1.0, "매수금액": 100},
    2: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    3: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    4: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    5: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    6: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    7: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    8: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    9: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    10: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100},
    **{i: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100} for i in range(11, 26)},
    **{i: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100} for i in range(26, 46)},
    **{i: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100} for i in range(46, 71)},
    **{i: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100} for i in range(71, 91)},
    **{i: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100} for i in range(91, 101)},
    **{i: {"매수간격": -0.7, "매도간격": 1.0, "매수금액": 100} for i in range(101, 151)},
}

# 📌 PER_SYMBOL_GRID
# - 종목별로 GRID_TEMPLATE을 오버라이드하고 싶을 때 사용
PER_SYMBOL_GRID: Dict[str, Dict[int, Dict[str, Any]]] = {
    # "ETH/USDT:USDT": {
    #     1: {"매수간격": 0.0, "매도간격": 1.0, "매수금액": 150},
    # },
}

# 트레이드 설정 빌드 (종목별 그리드 + 파일 경로 + 수수료율)
trade_config: Dict[str, Dict[str, Any]] = {}
for ticker in 종목코드목록:
    base_symbol = ticker.split('/')[0]
    grid = copy.deepcopy(GRID_TEMPLATE)
    if ticker in PER_SYMBOL_GRID:
        grid.update(PER_SYMBOL_GRID[ticker])
    trade_config[ticker] = {
        # 거래 기록 엑셀 저장 경로 (EC2)
        "file_name": f"/var/autobot/bitget_grid/{base_symbol}-USDT_비트겟그리드_LONG폴.xlsx",
        # "file_name": f"./{base_symbol}-USDT_비트겟그리드_LONG폴.xlsx",
        "grid_config": grid,
        # 📌 수수료율 = 0.0008 (0.08%)
        # - Bitget USDT 무기한 taker 수수료 기준
        # - VIP 등급에 따라 변동 가능
        "수수료율": 0.0008,
    }

# --- 엑셀 컬럼 정의 (실제 체결가 + 슬리피지 컬럼 추가) ---
# - "매수가" / "매도가" 는 이제 실제 평균 체결가로 저장됨
# - "매수시현재가" / "매도시현재가" : 주문 직전 fetch_ticker로 조회한 시장가
# - "매수슬리피지%" / "매도슬리피지%" : 시장가 대비 체결가 차이 (%)
# ─────────────────────────────────────────────────────────────────
COLUMNS = [
    "종목", "차수",
    "매수날짜", "매수가", "매수수량", "매수금액",
    "매수시현재가", "매수슬리피지%",
    "최고수익률",
    "매도날짜", "매도가", "매도수량", "매도금액",
    "매도시현재가", "매도슬리피지%",
    "수수료", "실현손익", "수익률", "누적실현손익",
    "청산유형", "매수유형",
]

# --- 더미 매매 단일 원장 통합 상수 및 헬퍼 ---
DUMMY_BUY_TYPE_PREFIX = "더미_"
DUMMY_SELL_TYPES = {"더미청산", "더미전체청산"}
_last_level1_insufficient_ts: Dict[str, float] = {}


def 더미_매수유형_생성(base_type: str = "일반매수") -> str:
    """원본 매수유형을 원장 더미 매수유형('더미_...')으로 변환."""
    b = str(base_type or "일반매수").strip()
    if not b or b.lower() == "nan":
        b = "일반매수"
    return b if b.startswith(DUMMY_BUY_TYPE_PREFIX) else f"{DUMMY_BUY_TYPE_PREFIX}{b}"


def 더미_원본유형(매수유형: Any) -> str:
    """더미 매수유형('더미_...')에서 접두사를 제거한 원본 유형 문자열 반환."""
    if 매수유형 is None or pd.isna(매수유형):
        return "일반매수"
    s = str(매수유형).strip()
    if not s or s.lower() == "nan":
        return "일반매수"
    return s[len(DUMMY_BUY_TYPE_PREFIX):] if s.startswith(DUMMY_BUY_TYPE_PREFIX) else s


def 더미행_여부(row: Any) -> bool:
    """단일 원장 행이 더미 행인지 판별 (매수유형 접두사 + 청산유형 + 매수수량<=0 삼중 가드)."""
    if row is None:
        return False
    if hasattr(row, "get"):
        raw_btype = row.get("매수유형")
        if raw_btype is not None and pd.notna(raw_btype):
            if str(raw_btype).strip().startswith(DUMMY_BUY_TYPE_PREFIX):
                return True
        raw_ctype = row.get("청산유형")
        if raw_ctype is not None and pd.notna(raw_ctype):
            if str(raw_ctype).strip() in DUMMY_SELL_TYPES:
                return True
        raw_qty = row.get("매수수량")
        if raw_qty is not None and pd.notna(raw_qty):
            try:
                if float(raw_qty) <= 0.0:
                    return True
            except Exception:
                pass
    return False


def 더미행_마스크(df: pd.DataFrame) -> pd.Series:
    """DataFrame 전체에 대한 더미 행 Boolean 마스크."""
    if df is None:
        return pd.Series(dtype=bool)
    mask = pd.Series(False, index=df.index, dtype=bool)
    if df.empty:
        return mask
    if "매수유형" in df.columns:
        b_s = df["매수유형"].where(df["매수유형"].notna(), "").astype(str).str.strip()
        mask = mask | b_s.str.startswith(DUMMY_BUY_TYPE_PREFIX)
    if "청산유형" in df.columns:
        c_s = df["청산유형"].where(df["청산유형"].notna(), "").astype(str).str.strip()
        mask = mask | c_s.isin(DUMMY_SELL_TYPES)
    if "매수수량" in df.columns:
        qty_s = pd.to_numeric(df["매수수량"], errors="coerce")
        mask = mask | (qty_s.notna() & (qty_s <= 0.0))
    return mask


def 실매수_마스크(df: pd.DataFrame) -> pd.Series:
    """DataFrame 전체에 대한 실매수 행 Boolean 마스크."""
    if df is None:
        return pd.Series(dtype=bool)
    if df.empty:
        return pd.Series(False, index=df.index, dtype=bool)
    return ~더미행_마스크(df)


def _원장_컬럼타입_정규화(df: pd.DataFrame) -> pd.DataFrame:
    """신규/전체미청산 DataFrame에 매도 값 대입 시 pandas dtype 충돌 방지."""
    if df is None:
        return df
    for _str_col in ("청산유형", "매수유형"):
        if _str_col in df.columns and df[_str_col].dtype != object:
            df[_str_col] = df[_str_col].astype(object)
    for _dt_col in ("매수날짜", "매도날짜"):
        if _dt_col in df.columns:
            _s = pd.to_datetime(df[_dt_col], errors="coerce")
            if hasattr(_s.dt, "as_unit"):
                try:
                    _s = _s.dt.as_unit("us")
                except Exception:
                    pass
            df[_dt_col] = _s
    for _num_col in (
        "매도가", "매도수량", "매도금액", "매도시현재가", "매도슬리피지%",
        "수수료", "실현손익", "수익률", "누적실현손익",
    ):
        if _num_col in df.columns:
            df[_num_col] = pd.to_numeric(df[_num_col], errors="coerce").astype(float)
    return df


def _더미매수_원장추가(
    df: pd.DataFrame,
    file_name: str,
    Ticker: str,
    차수: int,
    현재가: float,
    buy_type: str = "일반매수",
) -> Tuple[pd.DataFrame, bool]:
    """더미 매수 1행을 원장(df)에 추가하고 저장 (동일 차수 미청산 중복 방지)."""
    if df is not None and not df.empty:
        if not df[(df["차수"] == int(차수)) & (df["매도날짜"].isnull())].empty:
            return df, False
    new_row = pd.DataFrame([{
        "종목": Ticker,
        "차수": int(차수),
        "매수날짜": 지금(),
        "매수가": float(현재가),
        "매수수량": 0.0,
        "매수금액": 0.0,
        "매수시현재가": float(현재가),
        "매수슬리피지%": 0.0,
        "최고수익률": 0.0,
        "매수유형": 더미_매수유형_생성(buy_type),
    }])
    if df is None or df.empty:
        df = new_row.reindex(columns=COLUMNS)
        df["매수날짜"] = pd.to_datetime(df["매수날짜"], errors="coerce")
        df["매도날짜"] = pd.to_datetime(df["매도날짜"], errors="coerce")
    else:
        df = pd.concat([df, new_row], ignore_index=True)
    매매기록저장(df, file_name)
    return df, True


def _더미_미청산_일괄마감(
    df: pd.DataFrame,
    현재가: float,
    누적_추적기: float,
    청산유형: str = "더미전체청산",
) -> int:
    """원장에 남아 있는 미청산 더미 행들을 거래소 주문 없이 수익 0으로 일괄 마감."""
    if df is None or df.empty:
        return 0
    dummy_indices = df.index[df["매도날짜"].isnull() & 더미행_마스크(df)]
    if len(dummy_indices) == 0:
        return 0
    _원장_컬럼타입_정규화(df)
    now_dt = 지금()
    for idx in dummy_indices:
        df.at[idx, "매도날짜"] = now_dt
        df.at[idx, "매도가"] = float(현재가)
        df.at[idx, "매도수량"] = 0.0
        df.at[idx, "매도금액"] = 0.0
        df.at[idx, "매도시현재가"] = float(현재가)
        df.at[idx, "매도슬리피지%"] = 0.0
        df.at[idx, "수수료"] = 0.0
        df.at[idx, "실현손익"] = 0.0
        df.at[idx, "수익률"] = 0.0
        df.at[idx, "누적실현손익"] = float(누적_추적기)
        df.at[idx, "청산유형"] = 청산유형
    return int(len(dummy_indices))


def _원장_미청산더미_상태생성(Ticker: str, df: Optional[pd.DataFrame] = None) -> Dict[str, Any]:
    """대시보드 상태 동기화용 미청산 더미 목록을 원장(df)에서 생성 (기존 insufficient_funds 스키마 호환)."""
    try:
        if df is None:
            file_name = (trade_config.get(Ticker) or {}).get("file_name")
            if not file_name:
                return {"attempts": []}
            df = 매매기록불러오기(file_name)
        if df is None or df.empty:
            return {"attempts": []}
        dummy_open = df[df["매도날짜"].isnull() & 더미행_마스크(df)]
        if dummy_open.empty:
            return {"attempts": []}
        attempts: List[Dict[str, Any]] = []
        for _, r in dummy_open.sort_values(by=["차수"], kind="stable").iterrows():
            try:
                lvl = int(r["차수"])
                px = float(r["매수가"])
                if lvl <= 0 or px <= 0:
                    continue
                buy_dt = pd.to_datetime(r.get("매수날짜"), errors="coerce")
                ts_iso = buy_dt.to_pydatetime().isoformat() if pd.notna(buy_dt) else 지금().isoformat()
                attempts.append({
                    "차수": lvl,
                    "price": px,
                    "buy_type": 더미_원본유형(r.get("매수유형")),
                    "timestamp": ts_iso,
                })
            except Exception:
                continue
        return {"attempts": attempts}
    except Exception:
        return {"attempts": []}


# ===============================
# 안전 종료 처리 (SIGINT / SIGTERM)
# ===============================
# Ctrl+C(SIGINT) 또는 'pkill -TERM' 수신 시
# 진행 중인 작업을 마치고 깔끔하게 종료
shutdown_requested = False

def signal_handler(signum, frame):
    """종료 신호 수신 핸들러"""
    global shutdown_requested
    sig_name = "SIGINT" if signum == signal.SIGINT else "SIGTERM"
    print(f"\n[신호 수신] {sig_name} → 진행 중 작업 마치고 안전 종료합니다.")
    shutdown_requested = True

signal.signal(signal.SIGINT, signal_handler)
signal.signal(signal.SIGTERM, signal_handler)


# ===============================
# 파일 유틸 (엑셀 거래 기록 + 메모리 캐시)
# ===============================
# - 1초 고속 폴링 시 매초 디스크 I/O 및 openpyxl XML 압축 해제/파싱으로 인한
#   EC2 CPU 크레딧 소모를 방지하기 위해 파일 수정 시각(mtime) 기반 메모리 캐시를 운용합니다.
# - 평상시 폴링: 디스크 읽기 없이 RAM에서 즉시 복사본 반환 (0.0001초)
# - 매수/매도/고점 갱신 저장 시: 디스크 엑셀 저장과 동시에 메모리 캐시 즉시 동기화
# - 외부 수동 수정 시: os.path.getmtime 변경을 자동 감지하여 디스크에서 재로드
_excel_memory_cache: Dict[str, Dict[str, Any]] = {}


def _엑셀캐시_갱신(file_name: str, df: pd.DataFrame):
    """저장 또는 로드 직후 현재 파일의 mtime과 DataFrame 복사본을 메모리에 캐싱"""
    try:
        if os.path.exists(file_name):
            mtime = os.path.getmtime(file_name)
            _excel_memory_cache[file_name] = {
                "mtime": mtime,
                "df": df.copy(),
            }
    except Exception as e:
        print(f"[엑셀 캐시 갱신 실패] {e}")


def initialize_excel_file(file_name: str):
    """엑셀 파일이 없으면 컬럼만 있는 빈 파일 생성 및 메모리 캐시 적재"""
    if not os.path.exists(file_name):
        os.makedirs(os.path.dirname(file_name), exist_ok=True)
        df = pd.DataFrame(columns=COLUMNS)
        df.to_excel(file_name, index=False, engine="openpyxl")
        _엑셀캐시_갱신(file_name, df)
    else:
        매매기록불러오기(file_name)


def 매매기록불러오기(file_name: str) -> pd.DataFrame:
    """엑셀에서 거래 기록 로드 (mtime 기반 메모리 캐시 우선 조회, 날짜 컬럼 datetime 변환 포함)"""
    try:
        if os.path.exists(file_name):
            current_mtime = os.path.getmtime(file_name)
            cached = _excel_memory_cache.get(file_name)
            if cached is not None and cached.get("mtime") == current_mtime:
                return cached["df"].copy()

        df = pd.read_excel(file_name, engine="openpyxl")
        for _dt_col in ("매수날짜", "매도날짜"):
            if _dt_col in df:
                _s = pd.to_datetime(df[_dt_col], errors="coerce")
                if hasattr(_s.dt, "as_unit"):
                    try:
                        _s = _s.dt.as_unit("us")
                    except Exception:
                        pass
                df[_dt_col] = _s

        # --- 누락된 신규 컬럼 자동 보완 ---
        # - 기존 엑셀 파일이 있는 경우 신규 컬럼이 없을 수 있음
        # - 누락된 컬럼은 NaN으로 채워서 호환성 유지
        # ─────────────────────────────────────────────────────
        for col in COLUMNS:
            if col not in df.columns:
                df[col] = pd.NA
        # 컬럼 순서를 표준 순서로 재정렬
        df = df[COLUMNS]
        _엑셀캐시_갱신(file_name, df)

    except FileNotFoundError:
        df = pd.DataFrame(columns=COLUMNS)
        os.makedirs(os.path.dirname(file_name), exist_ok=True)
        df.to_excel(file_name, index=False, engine="openpyxl")
        _엑셀캐시_갱신(file_name, df)
    return df.copy()


def 매매기록저장(df: pd.DataFrame, file_name: str):
    """
    거래 기록 엑셀 저장 및 메모리 캐시 즉시 동기화

    [안전장치] 저장 직전에 누적실현손익 컬럼을 자동 재계산합니다.
    청산 완료된 행을 매도날짜 순으로 정렬해 실현손익의 누적합을 다시 기록하므로,
    어떤 상황에서도 "실현손익 합계 = 마지막 행의 누적실현손익" 이 항상 맞습니다.
    차수별 손익 값 자체는 건드리지 않습니다.
    """
    try:
        # 청산 완료된 행만 추출 (매도날짜가 NaT가 아닌 행)
        cleared_mask = df["매도날짜"].notna()
        if cleared_mask.any():
            # 더미 청산 행의 실현손익/수수료는 항상 0.0으로 보정하여 누적실현손익 오염 방지
            d_cleared = 더미행_마스크(df) & cleared_mask
            if d_cleared.any():
                _원장_컬럼타입_정규화(df)
                df.loc[d_cleared, "실현손익"] = 0.0
                df.loc[d_cleared, "수수료"] = 0.0
            # 매도날짜 시간순으로 정렬한 인덱스 순서로 cumsum 계산
            cleared_df = df[cleared_mask].copy()
            cleared_df = cleared_df.sort_values(by=["매도날짜"], kind="stable")
            # 실현손익 NaN은 0으로 처리하여 누적합 계산
            cleared_df["누적실현손익"] = cleared_df["실현손익"].fillna(0).cumsum()
            # 원본 df의 해당 인덱스에 재계산된 누적값 반영
            df.loc[cleared_df.index, "누적실현손익"] = cleared_df["누적실현손익"]
            # 미청산 행의 누적실현손익은 명시적으로 NaN 유지
            df.loc[~cleared_mask, "누적실현손익"] = pd.NA
    except Exception as e:
        # 재계산 실패해도 원본 저장은 진행 (안전성)
        print(f"[누적실현손익 재계산 실패 - 원본대로 저장] {e}")

    # pandas to_excel() 기본 동작은 워크북 전체를 새로 만들어
    # '일일정산' 시트를 지워버린다. 거래 시트만 교체하고 나머지는 유지.
    if os.path.exists(file_name):
        try:
            with pd.ExcelWriter(
                file_name, engine="openpyxl", mode="a", if_sheet_exists="replace"
            ) as writer:
                names = list(writer.book.sheetnames)
                trade_sheet = "Sheet1"
                if names and names[0] != "일일정산":
                    trade_sheet = names[0]
                elif "Sheet1" in names:
                    trade_sheet = "Sheet1"
                df.to_excel(writer, index=False, sheet_name=trade_sheet)
            _엑셀캐시_갱신(file_name, df)
            return
        except Exception as e:
            print(f"[엑셀 시트 유지 저장 실패 → 전체 덮어쓰기] {e}")
    df.to_excel(file_name, index=False, engine="openpyxl")
    _엑셀캐시_갱신(file_name, df)


# --- 누적실현손익 시작값 안전 조회 (max() 버그 수정) ---
def 직전누적실현손익(df: pd.DataFrame) -> float:
    """
    가장 최근 청산된 행의 '누적실현손익' 값을 반환.
    - dropna().max() 사용 X: 음수 누적이 발생하면 옛날 양수를 잘못 가져옴
    - 매도날짜 기준 시간순 정렬 후 마지막 행의 값을 사용 → 진짜 직전 누적값
    - 청산 기록이 없으면 0.0 반환

    [중요] 이 함수는 한 청산 시작 시점에서 1회만 호출하고,
           이후 같은 청산 함수 내부에서는 '변수로 누적'해야 합니다.
           (이 함수를 매 차수 청산마다 호출하면 같은 값을 반복 반환할 수 있음)
    """
    try:
        # "매도날짜"가 NaN이 아닌 행만 (즉 청산 완료된 행만)
        cleared = df[df["매도날짜"].notna()].copy()
        if cleared.empty:
            return 0.0
        # 매도날짜 시간순 정렬, 마지막 행의 누적실현손익 추출
        cleared_sorted = cleared.sort_values(by=["매도날짜"], na_position="last")
        last_value = cleared_sorted.iloc[-1]["누적실현손익"]
        if pd.isna(last_value):
            return 0.0
        return float(last_value)
    except Exception as e:
        print(f"[직전누적실현손익 조회 오류] {e}")
        return 0.0


# ===============================
# 재진입 차단 유틸 (락 파일 기반)
# ===============================
def _reentry_lock_path(Ticker: str) -> str:
    """재진입 차단 락 파일 경로"""
    safe = Ticker.replace('/', '_').replace(':', '_')
    return f"/var/autobot/bitget_grid/.{safe}_no_reentry_gridlong.lock"

def 재진입차단여부(Ticker: str) -> bool:
    """현재 재진입이 차단되어 있는지 확인"""
    return os.path.exists(_reentry_lock_path(Ticker))

def 재진입차단설정(Ticker: str):
    """재진입여부=False일 때 락 파일 생성"""
    if not 재진입여부:
        try:
            os.makedirs("/var/autobot/bitget_grid", exist_ok=True)
            with open(_reentry_lock_path(Ticker), "w") as f:
                f.write("locked")
        except Exception as e:
            print(f"[재진입 차단 저장 오류] {e}")

def 재진입차단해제(Ticker: str):
    """락 파일 제거 (수동 재개용)"""
    path = _reentry_lock_path(Ticker)
    if os.path.exists(path):
        try:
            os.remove(path)
        except Exception as e:
            print(f"[재진입 차단 해제 오류] {e}")


# --- 총 수익 청산 락 파일 유틸 ---
# 총 수익 목표 도달로 전체 청산이 한 번 일어나면 이 락 파일이 생성됩니다.
# 이후 봇이 재실행되어도 이 락이 있으면 매수가 차단됩니다.
# 다시 그리드를 시작하려면 락 파일을 수동으로 삭제해야 합니다.
def _총수익청산락_경로(Ticker: str) -> str:
    """총 수익 청산 락 파일 경로"""
    safe = Ticker.replace('/', '_').replace(':', '_')
    return f"/var/autobot/bitget_grid/.{safe}_total_profit_target_reached.lock"

def 총수익청산락_여부(Ticker: str) -> bool:
    """총 수익 청산 락이 걸려있는지 확인"""
    return os.path.exists(_총수익청산락_경로(Ticker))

def 총수익청산락_설정(Ticker: str, info: str = ""):
    """총 수익 청산 락 파일 생성 (정보 기록 포함)"""
    try:
        os.makedirs("/var/autobot/bitget_grid", exist_ok=True)
        with open(_총수익청산락_경로(Ticker), "w") as f:
            f.write(f"locked at {지금().strftime('%Y-%m-%d %H:%M:%S')}\n{info}")
    except Exception as e:
        print(f"[총수익청산락 설정 실패] {e}")

def 총수익청산락_해제(Ticker: str):
    """총 수익 청산 락 파일 제거 (수동 재시작용)"""
    path = _총수익청산락_경로(Ticker)
    if os.path.exists(path):
        try:
            os.remove(path)
        except Exception as e:
            print(f"[총수익청산락 해제 실패] {e}")


# --- 총 수익 사이클 baseline (RESTART 무한 재청산 방지) ---
# 사이클 수익 = (미실현 + 누적실현) - baseline
# RESTART/부트스트랩 시 baseline 갱신 + cycle_count(+1)
# cycle_count: 현재 진행 중인 회차 (1부터, 파일 없으면 1)
def _총수익_baseline_경로(Ticker: str) -> str:
    safe = Ticker.replace('/', '_').replace(':', '_')
    return f"/var/autobot/bitget_grid/.{safe}_total_profit_baseline.json"

def 총수익_baseline_상태조회(Ticker: str) -> Tuple[float, int]:
    """[반환] (baseline, cycle_count) — 파일 없으면 (0.0, 1)"""
    path = _총수익_baseline_경로(Ticker)
    if not os.path.exists(path):
        return 0.0, 1
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        baseline = float(data.get("baseline", 0.0))
        raw_c = data.get("cycle_count", 1)
        try:
            cycle_count = int(raw_c)
        except (TypeError, ValueError):
            cycle_count = 1
        if cycle_count < 1:
            cycle_count = 1
        return baseline, cycle_count
    except Exception as e:
        print(f"[총수익 baseline 로드 실패] {e}")
        return 0.0, 1

def 총수익_baseline_조회(Ticker: str) -> float:
    baseline, _ = 총수익_baseline_상태조회(Ticker)
    return baseline

def 총수익_사이클회차_조회(Ticker: str) -> int:
    _, cycle_count = 총수익_baseline_상태조회(Ticker)
    return cycle_count

def 총수익_baseline_저장(
    Ticker: str,
    baseline: float,
    cycle_count: Optional[int] = None,
):
    """cycle_count를 넘기면 그대로 저장, None이면 기존 회차 유지."""
    try:
        _, prev_c = 총수익_baseline_상태조회(Ticker)
        if cycle_count is None:
            cycle_count = prev_c
        cycle_count = max(1, int(cycle_count))
        os.makedirs("/var/autobot/bitget_grid", exist_ok=True)
        with open(_총수익_baseline_경로(Ticker), "w", encoding="utf-8") as f:
            json.dump(
                {
                    "baseline": float(baseline),
                    "cycle_count": cycle_count,
                    "updated_at": 지금().strftime("%Y-%m-%d %H:%M:%S"),
                },
                f,
                ensure_ascii=False,
                indent=2,
            )
        print(
            f"📌 [baseline] {Ticker} → {float(baseline):+.4f} USDT | "
            f"사이클 {cycle_count}회차",
            flush=True,
        )
        try:
            봇_상태_동기화(Ticker)
        except Exception:
            pass
    except Exception as e:
        print(f"[총수익 baseline 저장 실패] {e}")

def 총수익_baseline_부트스트랩(Ticker: str):
    """
    시작 시 사이클 수익이 이미 목표 이상이면 baseline을 현재 누적으로 맞추고 회차 +1.
    (구버전 RESTART 무한 청산 상태 탈출용)
    """
    if not TOTAL_PROFIT_TARGET_ENABLE:
        return
    누적 = 누적실현손익_조회(Ticker)
    baseline, cycle_count = 총수익_baseline_상태조회(Ticker)
    사이클 = 누적 - baseline
    if 사이클 >= TOTAL_PROFIT_TARGET_USDT:
        다음회차 = cycle_count + 1
        총수익_baseline_저장(Ticker, 누적, cycle_count=다음회차)
        print(
            f"📌 [baseline 부트스트랩] {Ticker} 사이클수익 {사이클:+.4f} ≥ 목표 "
            f"→ baseline {baseline:+.4f} → {누적:+.4f} | "
            f"{cycle_count}회차 → {다음회차}회차",
            flush=True,
        )


# ===============================
# 매수 쿨링타임 상태 (JSON 파일)
# ===============================
# 필드:
#   cooldown_until (ISO|null)
#   rebase_anchor  (float|null) — 쿨링 해제 시점 가격 A (고정)
#   trail_low      (float|null) — 해제 후 ≤A 구간에서 추적한 저점
#   activated_at / pending_rebase
def _쿨링상태_경로(Ticker: str) -> str:
    safe = Ticker.replace('/', '_').replace(':', '_')
    base_dir = "/var/autobot/bitget_grid" if os.path.exists("/var/autobot/bitget_grid") else "."
    return os.path.join(base_dir, f".{safe}_buy_cooldown.json")

def 쿨링상태로드(Ticker: str) -> Dict[str, Any]:
    path = _쿨링상태_경로(Ticker)
    default: Dict[str, Any] = {
        "cooldown_until": None,
        "rebase_anchor": None,
        "trail_low": None,
        "activated_at": None,
        "pending_rebase": False,
    }
    if not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        for k, v in default.items():
            if k not in data:
                data[k] = v
        return data
    except Exception as e:
        print(f"[쿨링상태 로드 실패] {e}")
        return default

def 쿨링상태저장(Ticker: str, state: Dict[str, Any]):
    try:
        path = _쿨링상태_경로(Ticker)
        base_dir = os.path.dirname(path)
        if base_dir and not os.path.exists(base_dir):
            os.makedirs(base_dir, exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        try:
            봇_상태_동기화(Ticker)
        except Exception:
            pass
    except Exception as e:
        print(f"[쿨링상태 저장 실패] {e}")

def 쿨링여부(Ticker: str) -> bool:
    """쿨링 중이면 True (매수 차단). 만료됐으면 pending_rebase 표시 후 False."""
    if not BUY_COOLDOWN_ENABLE:
        return False
    state = 쿨링상태로드(Ticker)
    until_s = state.get("cooldown_until")
    if not until_s:
        return False
    try:
        until = datetime.fromisoformat(until_s)
        if until.tzinfo is not None:
            until = until.astimezone(KST).replace(tzinfo=None)
    except Exception:
        return False
    if 지금() < until:
        return True
    # 쿨링 만료 → 재개 시 rebase를 위해 플래그 남김
    if not state.get("pending_rebase") and state.get("rebase_anchor") is None:
        state["cooldown_until"] = None
        state["pending_rebase"] = True
        쿨링상태저장(Ticker, state)
    elif state.get("cooldown_until"):
        state["cooldown_until"] = None
        쿨링상태저장(Ticker, state)
    return False

def 쿨링시작(Ticker: str):
    """30분 매수 쿨링 시작"""
    now = 지금()
    state = 쿨링상태로드(Ticker)
    state["cooldown_until"] = (now + timedelta(seconds=BUY_COOLDOWN_PAUSE_SEC)).isoformat()
    state["activated_at"] = now.isoformat()
    state["rebase_anchor"] = None
    state["trail_low"] = None
    state["pending_rebase"] = False
    쿨링상태저장(Ticker, state)

def 쿨링_rebase_적용(Ticker: str, 현재가: float) -> bool:
    """
    쿨링 만료 후 첫 매수 폴링에서 해제 기준가 A와 저점(trail_low)을 설정.
    A는 고정, trail_low는 ≤A 구간에서만 하향 갱신.
    적용했으면 True (텔레그램 알림용).
    """
    if not BUY_COOLDOWN_ENABLE or 현재가 <= 0:
        return False
    state = 쿨링상태로드(Ticker)
    if not state.get("pending_rebase"):
        return False
    if state.get("rebase_anchor") is not None:
        state["pending_rebase"] = False
        쿨링상태저장(Ticker, state)
        return False
    px = float(현재가)
    state["rebase_anchor"] = px  # A (고정)
    state["trail_low"] = px
    state["pending_rebase"] = False
    state["cooldown_until"] = None
    쿨링상태저장(Ticker, state)
    return True

def 쿨링_rebase_저점갱신(Ticker: str, 현재가: float) -> bool:
    """
    쿨링 해제 후 현재가 ≤ A 일 때 trail_low를 저점 트레일(하향만).
    갱신 시 True.
    """
    if not BUY_COOLDOWN_ENABLE or 현재가 <= 0:
        return False
    state = 쿨링상태로드(Ticker)
    anchor = state.get("rebase_anchor")
    if anchor is None:
        return False
    try:
        A = float(anchor)
    except (TypeError, ValueError):
        return False
    px = float(현재가)
    if px > A:
        return False
    try:
        low = float(state["trail_low"]) if state.get("trail_low") is not None else A
    except (TypeError, ValueError):
        low = A
    if px < low:
        state["trail_low"] = px
        쿨링상태저장(Ticker, state)
        return True
    if state.get("trail_low") is None:
        state["trail_low"] = low
        쿨링상태저장(Ticker, state)
    return False

def 쿨링_rebase_앵커조회(Ticker: str) -> Optional[float]:
    """쿨링 해제 시점 기준가 A 조회."""
    state = 쿨링상태로드(Ticker)
    anchor = state.get("rebase_anchor")
    if anchor is None:
        return None
    try:
        return float(anchor)
    except (TypeError, ValueError):
        return None

def 쿨링_rebase_저점조회(Ticker: str) -> Optional[float]:
    """저점 트레일 값. 없으면 A로 대체."""
    state = 쿨링상태로드(Ticker)
    A = state.get("rebase_anchor")
    if A is None:
        return None
    try:
        A_f = float(A)
    except (TypeError, ValueError):
        return None
    low = state.get("trail_low")
    if low is None:
        return A_f
    try:
        return float(low)
    except (TypeError, ValueError):
        return A_f

def 쿨링_rebase_클리어(Ticker: str):
    state = 쿨링상태로드(Ticker)
    state["rebase_anchor"] = None
    state["trail_low"] = None
    state["pending_rebase"] = False
    쿨링상태저장(Ticker, state)


# =========================================================
# 📌 쿨링 공백 복원 롤다운 그리드 모듈 (v2.1)
# =========================================================

def _gap_state_path(Ticker: str) -> str:
    """공백 복원 예약 주문 상태 파일 경로"""
    safe = Ticker.replace("/", "_").replace(":", "_")
    base_dir = "/var/autobot/bitget_grid" if os.path.exists("/var/autobot/bitget_grid") else "."
    return os.path.join(base_dir, f".{safe}_gap_orders.json")

def 공백복원_상태로드(Ticker: str) -> Dict[str, Any]:
    """공백 예약 주문 상태 로드"""
    path = _gap_state_path(Ticker)
    if not os.path.exists(path):
        return {"orders": [], "last_rebalance": None}
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"[공백복원 상태 로드 실패] {e}")
        return {"orders": [], "last_rebalance": None}

def 공백복원_상태저장(Ticker: str, state: Dict[str, Any]):
    """공백 예약 주문 상태 원자적(Atomic) 영속화 저장"""
    path = _gap_state_path(Ticker)
    try:
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        try:
            봇_상태_동기화(Ticker)
        except Exception:
            pass
    except Exception as e:
        print(f"[공백복원 상태 저장 실패] {e}")

def 공백복원_상태클리어(Ticker: str, clear_insufficient_funds: bool = False):
    """공백 예약 주문 상태 초기화"""
    공백복원_상태저장(Ticker, {"orders": [], "last_rebalance": None})

def 공백복원_예약차수_조회(Ticker: str) -> Tuple[bool, int, float, set]:
    """
    현재 대기 중인 공백 복원 예약 차수 정보 조회.
    [반환] (has_pending, next_gap_level, next_gap_target_price, pending_levels_set)
    - next_gap_level: 현재 가장 아래(다음 체결 대상)에 위치한 공백 예약 차수 번호
    - next_gap_target_price: next_gap_level의 예약 매수 목표가
    - pending_levels_set: 아직 체결되지 않고 대기 중인 모든 공백 복원 예약 차수 집합
    """
    if not GAP_RECONSTRUCTION_ENABLE:
        return False, 0, 0.0, set()
    state = 공백복원_상태로드(Ticker)
    orders = state.get("orders", [])
    if not orders:
        return False, 0, 0.0, set()
    try:
        first_ord = orders[0]
        cur_step = int(first_ord.get("step", 1) or 1)
        base_lvl = int(state.get("base_level", 0) or 0)
        next_lvl = int(first_ord.get("level", base_lvl - cur_step if base_lvl > 0 else 0) or 0)
        target_px = float(first_ord.get("target_price", 0.0) or 0.0)
        rem_cnt = int(state.get("remaining_count", len(orders)) or len(orders))
        top_ceil = int(state.get("top_ceiling", 0) or 0)
        pending_set = set()
        if next_lvl > 0 and rem_cnt > 0:
            for idx in range(rem_cnt):
                lvl = next_lvl - idx
                if lvl <= 0 or (top_ceil > 0 and lvl <= top_ceil):
                    break
                pending_set.add(lvl)
        return True, next_lvl, target_px, pending_set
    except Exception as e:
        print(f"[공백복원 예약차수 조회 오류] {e}")
        return False, 0, 0.0, set()


# =========================================================
# 📌 레거시 잔고부족 더미 JSON 1회성 원장 이관 유틸
# =========================================================

def _insufficient_funds_state_path(Ticker: str) -> str:
    """레거시 잔고 부족 매수 시도 JSON 파일 경로 (기동 시 1회성 원장 이관용)"""
    safe = Ticker.replace('/', '_').replace(':', '_')
    base_dir = "/var/autobot/bitget_grid" if os.path.exists("/var/autobot/bitget_grid") else "."
    return os.path.join(base_dir, f".{safe}_insufficient_funds.json")


def _레거시_더미JSON_원장이관(Ticker: str) -> int:
    """
    기존 .insufficient_funds.json 에 남아 있던 미청산 더미 기록을
    단일 엑셀 원장(df)으로 1회성 자동 이관하고 원본 파일은 .migrated 로 백업.
    (1차 더미는 예외 정책에 따라 이관하지 않고 건너뜀)
    """
    path = _insufficient_funds_state_path(Ticker)
    if not os.path.exists(path):
        return 0
    migrated_count = 0
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        attempts = data.get("attempts", []) if isinstance(data, dict) else []
        file_name = (trade_config.get(Ticker) or {}).get("file_name")
        if file_name and attempts:
            df = 매매기록불러오기(file_name)
            open_levels = (
                set(int(x) for x in df[df["매도날짜"].isnull()]["차수"].dropna())
                if (df is not None and not df.empty)
                else set()
            )
            new_rows = []
            for a in sorted(attempts, key=lambda x: int(x.get("차수", 0) or 0)):
                try:
                    lvl = int(a.get("차수", 0) or 0)
                    px = float(a.get("price", 0.0) or 0.0)
                except Exception:
                    continue
                if lvl <= 1 or px <= 0.0 or lvl in open_levels:
                    continue
                btype = 더미_원본유형(a.get("buy_type"))
                ts = pd.to_datetime(a.get("timestamp"), errors="coerce")
                if pd.notna(ts):
                    ts_dt = ts.to_pydatetime()
                    if ts_dt.tzinfo is not None:
                        ts_dt = ts_dt.astimezone(KST).replace(tzinfo=None)
                else:
                    ts_dt = 지금()
                new_rows.append({
                    "종목": Ticker,
                    "차수": lvl,
                    "매수날짜": ts_dt,
                    "매수가": px,
                    "매수수량": 0.0,
                    "매수금액": 0.0,
                    "매수시현재가": px,
                    "매수슬리피지%": 0.0,
                    "최고수익률": 0.0,
                    "매수유형": 더미_매수유형_생성(btype),
                })
                open_levels.add(lvl)
                migrated_count += 1
            if new_rows:
                add_df = pd.DataFrame(new_rows)
                if df is None or df.empty:
                    df = add_df.reindex(columns=COLUMNS)
                    df["매수날짜"] = pd.to_datetime(df["매수날짜"], errors="coerce")
                    df["매도날짜"] = pd.to_datetime(df["매도날짜"], errors="coerce")
                else:
                    df = pd.concat([df, add_df], ignore_index=True)
                매매기록저장(df, file_name)
        os.replace(path, path + ".migrated")
        if migrated_count > 0:
            print(f"🔄 [레거시 더미 이관] {Ticker}: {migrated_count}건 원장 이관 완료 ({path}.migrated)", flush=True)
    except Exception as e:
        print(f"⚠️ [레거시 더미 JSON 이관 실패] {Ticker}: {e}", flush=True)
    return migrated_count

def 라이딩_보존매도선_계산(최고수익률: float, mode: Optional[str] = None) -> Tuple[float, str]:
    """
    추세 라이딩 중 차수의 최고수익률과 모드에 따라 동적 이익 보존 매도선(%) 및 라벨 반환.
    - "PROFIT_RATIO": 고점 >= 1.5% 시 max(1.0%, 고점 * 0.70), 미만 시 1.0%
    - "STEP_LOCK": 고점 >= (k * 2.0% + 0.4%) 시 (k * 2.0)% 잠금, 미만 시 1.0%
    - "STAGE1_ONLY": 고정 +1.0%
    - "ALL": 일반 2단계 트레일링(+1.2% 이상 시 고점 - 0.2%)
    - "OFF": 매도 금지(0.0, "")
    """
    eff_mode = str(mode or TREND_RIDING_SELL_MODE or "STAGE1_ONLY").upper().strip()
    peak = float(최고수익률 or 0.0)
    stage1 = float(TRAIL_STAGE1_PCT)

    if eff_mode == "OFF" or peak < stage1:
        return 0.0, ""

    if eff_mode == "PROFIT_RATIO":
        if peak >= float(RIDING_PROFIT_LOCK_ACTIVATE_PCT):
            floor_pct = max(stage1, round(peak * float(RIDING_PROFIT_LOCK_RATIO), 4))
            ratio_pct = int(round(float(RIDING_PROFIT_LOCK_RATIO) * 100))
            return floor_pct, f"라이딩-비례보존({ratio_pct}%)"
        return stage1, "1차-라이딩보존"

    if eff_mode == "STEP_LOCK":
        unit = max(0.1, float(RIDING_STEP_UNIT_PCT))
        buf = max(0.0, float(RIDING_STEP_BUFFER_PCT))
        if peak >= (unit + buf):
            step_k = int((peak - buf + 1e-9) // unit)
            if step_k >= 1:
                floor_pct = max(stage1, round(step_k * unit, 4))
                return floor_pct, f"라이딩-{step_k}단보존({floor_pct:g}%)"
        return stage1, "1차-라이딩보존"

    if eff_mode == "ALL":
        if peak >= float(TRAIL_STAGE2_PCT):
            return round(peak - float(TRAIL_DISTANCE_PCT), 4), "2차"
        return stage1, "1차"

    return stage1, "1차-라이딩보존"


# =========================================================
# 🛟 D 전략: 구제 적립금 상계 청산 상태·자금·복원 유틸
# =========================================================
_최근_현재가_캐시: Dict[str, float] = {}
_offset_recovery_notified_tickers: set = set()


def _offset_rescue_state_path(Ticker: str) -> str:
    """D 전략 구제 적립금 상태 파일 경로"""
    safe = Ticker.replace('/', '_').replace(':', '_')
    base_dir = "/var/autobot/bitget_grid" if os.path.exists("/var/autobot/bitget_grid") else "."
    return os.path.join(base_dir, f".{safe}_offset_rescue.json")


def _offset_rescue_default_state() -> Dict[str, Any]:
    return {
        "offset_pool_usdt": 0.0,
        "offset_total_saved_usdt": 0.0,
        "offset_total_used_usdt": 0.0,
        "offset_partial_count": 0,
        "offset_trimmed_count": 0,
        "last_saved_at": "",
        "last_trimmed_at": "",
        "empty_reentry_until": 0.0,
    }


def _구제적립금_엑셀복구(Ticker: str) -> Tuple[Dict[str, Any], bool]:
    """
    .offset_rescue.json 유실/손상 시 엑셀의 구제부분상계·구제상계청산 이력을 역산 복구.
    보수적 안전 원칙에 따라 offset_pool_usdt 는 0.0 으로 초기화합니다.
    """
    recovered = _offset_rescue_default_state()
    has_history = False
    try:
        cfg = trade_config.get(Ticker) or {}
        file_name = cfg.get("file_name")
        if file_name and os.path.exists(file_name):
            df = 매매기록불러오기(file_name)
            if df is not None and not df.empty and "청산유형" in df.columns:
                t_col = df["청산유형"].astype(str)
                offset_df = df[t_col.isin(["구제부분상계", "구제상계청산"])]
                if not offset_df.empty:
                    has_history = True
                    recovered["offset_partial_count"] = int((offset_df["청산유형"].astype(str) == "구제부분상계").sum())
                    recovered["offset_trimmed_count"] = int((offset_df["청산유형"].astype(str) == "구제상계청산").sum())
                    pnl_vals = pd.to_numeric(offset_df["실현손익"], errors="coerce").fillna(0.0)
                    recovered["offset_total_used_usdt"] = round(
                        float(pnl_vals.apply(lambda v: abs(min(0.0, float(v)))).sum()), 6
                    )
                    sell_dates = pd.to_datetime(offset_df["매도날짜"], errors="coerce").dropna()
                    if not sell_dates.empty:
                        recovered["last_trimmed_at"] = sell_dates.max().isoformat()
    except Exception as e:
        print(f"⚠️ [구제적립금 엑셀 역산 복구 오류] {Ticker}: {e}", flush=True)
    return recovered, has_history


def 구제적립금_상태저장(Ticker: str, state: Dict[str, Any], sync: bool = True) -> None:
    """구제 적립금 상태 원자적(Atomic) 저장"""
    try:
        path = _offset_rescue_state_path(Ticker)
        base_dir = os.path.dirname(path)
        if base_dir and not os.path.exists(base_dir):
            os.makedirs(base_dir, exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        if sync:
            try:
                봇_상태_동기화(Ticker)
            except Exception:
                pass
    except Exception as e:
        print(f"[구제적립금 상태 저장 실패] {e}", flush=True)


def _구제적립금_복구알림(Ticker: str, recovered: Dict[str, Any], reason: str) -> None:
    if Ticker in _offset_recovery_notified_tickers:
        return
    _offset_recovery_notified_tickers.add(Ticker)
    try:
        sym = Ticker.split("/")[0]
        telegram_alert.SendMessage(
            f"⚠️ *[{sym}_구제 적립금 상태파일 복구 알림]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"📝 *사유*: `{reason}`\n"
            f"🏦 *적립금 초기화*: `0.0000 USDT` (과다 소각 방지 안전 초기화)\n"
            f"🛟 *엑셀 이력 복구*: 부분 `{recovered['offset_partial_count']}회` / 완판 `{recovered['offset_trimmed_count']}회` / 누적소각 `{recovered['offset_total_used_usdt']:,.4f} USDT`\n"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"━━━━━━━━━━━━━━━"
        )
    except Exception:
        pass


def 구제적립금_상태로드(Ticker: str, auto_init: bool = False) -> Dict[str, Any]:
    """구제 적립금 상태 로드 (파일 손상·유실 시 엑셀 이력 기반 자동 복구)"""
    path = _offset_rescue_state_path(Ticker)
    default = _offset_rescue_default_state()
    if not os.path.exists(path):
        recovered, has_history = _구제적립금_엑셀복구(Ticker)
        if has_history:
            구제적립금_상태저장(Ticker, recovered, sync=False)
            _구제적립금_복구알림(Ticker, recovered, "상태 파일 유실 → 엑셀 이력 역산 복구")
            return recovered
        if auto_init:
            구제적립금_상태저장(Ticker, default, sync=False)
        return default

    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict) or "offset_pool_usdt" not in data:
            raise ValueError("invalid offset rescue state schema")
        merged = dict(default)
        merged.update(data)
        merged["offset_pool_usdt"] = round(max(0.0, float(merged.get("offset_pool_usdt") or 0.0)), 6)
        merged["offset_total_saved_usdt"] = round(max(0.0, float(merged.get("offset_total_saved_usdt") or 0.0)), 6)
        merged["offset_total_used_usdt"] = round(max(0.0, float(merged.get("offset_total_used_usdt") or 0.0)), 6)
        merged["offset_partial_count"] = int(merged.get("offset_partial_count") or 0)
        merged["offset_trimmed_count"] = int(merged.get("offset_trimmed_count") or 0)
        merged["empty_reentry_until"] = float(merged.get("empty_reentry_until") or 0.0)
        return merged
    except Exception as e:
        print(f"[구제적립금 상태 손상 감지 - 복구 진행] {Ticker}: {e}", flush=True)
        recovered, has_history = _구제적립금_엑셀복구(Ticker)
        구제적립금_상태저장(Ticker, recovered, sync=False)
        if has_history:
            _구제적립금_복구알림(Ticker, recovered, f"상태 파일 손상({type(e).__name__}) → 엑셀 이력 역산 복구")
        return recovered


def 구제적립금_대상없음_자동초기화(
    Ticker: str,
    현재가: float,
    df: Optional[pd.DataFrame] = None,
    reason: str = "",
    send_telegram: bool = True,
    sync: bool = True,
) -> Tuple[bool, float]:
    """
    구제 대상(<= OFFSET_TARGET_LOSS_PCT)이 0개이고 offset_pool_usdt > 0일 때
    잔여 적립금을 즉시 0.0으로 초기화합니다 (누적 적립·소각 통계는 100% 보존).
    1초 폴링 부하 방지를 위해 offset_pool_usdt <= 0이면 엑셀 조회 없이 즉시 반환합니다.
    """
    if (
        (not OFFSET_RESCUE_ENABLE)
        or (not OFFSET_RESET_POOL_WHEN_NO_TARGET)
        or float(현재가 or 0.0) <= 0.0
    ):
        return False, 0.0

    st = 구제적립금_상태로드(Ticker)
    prev_pool = float(st.get("offset_pool_usdt", 0.0))
    if prev_pool <= 0.0:
        return False, 0.0

    targets = 구제대상_목록조회(Ticker, df, 현재가)
    if targets:
        return False, prev_pool

    st["offset_pool_usdt"] = 0.0
    구제적립금_상태저장(Ticker, st, sync=False)
    if sync:
        try:
            봇_상태_동기화(Ticker, 현재가=현재가)
        except Exception as e:
            print(f"⚠️ [구제적립금 초기화 상태동기화 실패] {Ticker}: {e}", flush=True)

    reason_desc = reason or "구제대상 0개"
    print(
        f"🧹 [구제적립금 자동초기화] {Ticker} | 사유: {reason_desc} | "
        f"{prev_pool:.4f} → 0.0000 USDT (누적통계 보존)",
        flush=True,
    )
    if send_telegram:
        try:
            sym = Ticker.split("/")[0]
            telegram_alert.SendMessage(
                f"🧹 *[{sym}_구제 적립금 자동 초기화]*\n"
                f"━━━━━━━━━━━━━━━\n"
                f"📊 *종목*: `{Ticker}`\n"
                f"📝 *사유*: `{reason_desc}`\n"
                f"💵 *현재가*: `{float(현재가):.6f} USDT`\n"
                f"🏦 *적립금 잔액*: `{prev_pool:,.4f}` → `0.0000 USDT`\n"
                f"ℹ️ *안내*: `누적 적립·소각 통계 및 실제 계좌 잔고는 유지됨`\n"
                f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                f"━━━━━━━━━━━━━━━"
            )
        except Exception as e:
            print(f"[구제적립금 초기화 텔레그램 알림 실패] {e}", flush=True)
    return True, prev_pool


def 구제적립금_적립(
    Ticker: str,
    실현손익: float,
    현재가: float,
    df: Optional[pd.DataFrame] = None,
    source_label: str = "",
) -> Tuple[float, float]:
    """
    실제 그리드 익절 순수익 발생 시 구제 대상(-50% 이하)이 1개 이상 존재하면 적립.
    대상 0개 시 적립 중단(0%)하며, OFFSET_RESET_POOL_WHEN_NO_TARGET=True이면 잔여 풀을 0.0으로 초기화합니다.
    (더미 가상 매도에는 절대 연결하지 않음)
    """
    if (not OFFSET_RESCUE_ENABLE) or float(실현손익 or 0.0) <= 0.0 or float(OFFSET_PROFIT_SAVE_RATIO or 0.0) <= 0.0:
        return 0.0, 0.0

    targets = 구제대상_목록조회(Ticker, df, 현재가)
    st = 구제적립금_상태로드(Ticker)
    curr_pool = float(st.get("offset_pool_usdt", 0.0))
    if not targets:
        if OFFSET_RESET_POOL_WHEN_NO_TARGET and curr_pool > 0.0:
            reset_done, _ = 구제적립금_대상없음_자동초기화(
                Ticker, 현재가, df=df, reason="익절 시점 구제대상 0개", sync=False
            )
            if reset_done:
                return 0.0, 0.0
        return 0.0, curr_pool

    delta = round(float(실현손익) * float(OFFSET_PROFIT_SAVE_RATIO), 6)
    if delta <= 0.0:
        return 0.0, curr_pool

    st["offset_pool_usdt"] = round(curr_pool + delta, 6)
    st["offset_total_saved_usdt"] = round(float(st.get("offset_total_saved_usdt", 0.0)) + delta, 6)
    st["last_saved_at"] = 지금().isoformat()
    구제적립금_상태저장(Ticker, st, sync=False)
    print(
        f"🏦 [구제적립금 적립] {Ticker} | {source_label or '그리드익절'} "
        f"+{delta:.4f} USDT ({int(round(float(OFFSET_PROFIT_SAVE_RATIO) * 100))}%) "
        f"→ 풀 잔액 {st['offset_pool_usdt']:.4f} USDT (타겟 {len(targets)}개)",
        flush=True,
    )
    return delta, float(st["offset_pool_usdt"])


def 구제적립금_차감(
    Ticker: str,
    actual_loss: float,
    is_full: bool,
    empty_reentry_until: Optional[float] = None,
) -> Dict[str, Any]:
    """상계 매도 실체결 후 확정 손실만큼 적립금에서 차감 (음수 방지 0.0 하한 보정)"""
    used = max(0.0, float(actual_loss or 0.0))
    st = 구제적립금_상태로드(Ticker)
    st["offset_pool_usdt"] = round(max(0.0, float(st.get("offset_pool_usdt", 0.0)) - used), 6)
    st["offset_total_used_usdt"] = round(float(st.get("offset_total_used_usdt", 0.0)) + used, 6)
    if is_full:
        st["offset_trimmed_count"] = int(st.get("offset_trimmed_count", 0)) + 1
    else:
        st["offset_partial_count"] = int(st.get("offset_partial_count", 0)) + 1
    st["last_trimmed_at"] = 지금().isoformat()
    if empty_reentry_until is not None:
        st["empty_reentry_until"] = float(empty_reentry_until)
    구제적립금_상태저장(Ticker, st, sync=False)
    return st


def _그리드_열린차수_스냅샷(Ticker: str, 현재가: float = 0.0) -> Optional[List[Dict[str, Any]]]:
    """
    엑셀 원장의 미청산(매도날짜 없음) 행을 [{level, price, qty, time, peak_pct, riding_floor_pct, ...}] 로 변환.
    대시보드가 보유 차수를 '체결 로그 재구성' 대신 이 스냅샷 기준으로 표시한다.
    읽기에 실패하면 None (서버는 기존 체결 기반 재구성으로 폴백).
    """
    try:
        df = 매매기록불러오기(trade_config[Ticker]["file_name"])
        open_df = df[df["매도날짜"].isnull() & 실매수_마스크(df)]
        px_ref = float(현재가) if float(현재가 or 0.0) > 0 else float(_최근_현재가_캐시.get(Ticker, 0.0) or 0.0)
        lots: List[Dict[str, Any]] = []
        for _, r in open_df.sort_values(by=["차수"]).iterrows():
            buy_time = r.get("매수날짜")
            time_str = buy_time.strftime("%Y-%m-%d %H:%M:%S") if pd.notna(buy_time) else ""
            entry_px = float(r["매수가"])
            raw_peak = r.get("최고수익률")
            try:
                peak_val = float(raw_peak) if raw_peak is not None and pd.notna(raw_peak) else 0.0
            except (TypeError, ValueError):
                peak_val = 0.0
            floor_pct, floor_tag = 라이딩_보존매도선_계산(peak_val, TREND_RIDING_SELL_MODE)
            floor_px = round(entry_px * (1.0 + floor_pct / 100.0), 6) if (entry_px > 0 and floor_pct > 0) else 0.0
            is_rescue = bool(
                OFFSET_RESCUE_ENABLE
                and px_ref > 0
                and entry_px > 0
                and ((px_ref / entry_px) - 1.0) * 100.0 <= float(OFFSET_TARGET_LOSS_PCT)
            )
            lots.append({
                "level": int(r["차수"]),
                "price": round(entry_px, 6),
                "qty": round(float(r["매수수량"]), 6),
                "time": time_str,
                "peak_pct": round(peak_val, 4),
                "riding_floor_pct": round(floor_pct, 4),
                "riding_floor_price": floor_px,
                "riding_floor_tag": floor_tag,
                "is_rescue_target": is_rescue,
            })
        return lots
    except Exception as e:
        print(f"[열린 차수 스냅샷 생성 실패] {e}")
        return None


def _그리드_체결레코드(action: str, Ticker: str, level: int, price: float, amount: float,
                       fee: float = 0.0, pnl: float = 0.0, pnl_pct: float = 0.0,
                       note: str = "", event: str = "") -> Optional[Dict[str, Any]]:
    """시트 전송용 체결 레코드 생성 (trade_id 포함). 로거가 없으면 None."""
    if sheet_logger is None:
        return None
    try:
        return sheet_logger.make_trade_record(
            action=action, symbol=Ticker, level=f"{level}차", price=price, amount=amount,
            fee=fee, pnl=pnl, pnl_pct=pnl_pct, note=note, event=event,
            trade_id=f"grid-{event}-{level}-{int(time.time() * 1000)}",
        )
    except Exception as e:
        print(f"[시트 체결 레코드 생성 실패] {e}")
        return None


def _그리드_체결_일괄전송(records: List[Optional[Dict[str, Any]]]) -> None:
    """None 을 제외한 체결 레코드를 BATCH 로 한 번에 전송 (실패해도 매매 루프 영향 없음)"""
    try:
        recs = [r for r in records if r]
        if recs and sheet_logger is not None:
            sheet_logger.log_trades_batch(recs)
    except Exception as e:
        print(f"[시트 일괄 전송 실패] {e}")


def _대시보드용_공백예약_확장(Ticker: str, g_state: Dict[str, Any]) -> Dict[str, Any]:
    """
    로컬 gap_orders 상태(동적 재조정을 위해 다음 1개 주문만 보유)를
    대시보드 전송용으로 전체 잔여 공백 차수(base_level - step 역순) 목록으로 확장.
    - 구버전 대시보드 프론트엔드(base_level + o.step 계산)와 신버전(o.level 우선 참조) 모두에서
      28~33차 전체가 정확히 매핑되도록 base_level 앵커와 step/level 필드를 동시에 구성한다.
    - 로컬 파일은 절대 수정하지 않고 전송 복사본만 변환한다.
    """
    if not isinstance(g_state, dict):
        return {"orders": [], "last_rebalance": None}
    sync_g = copy.deepcopy(g_state)
    raw_orders = sync_g.get("orders", [])
    if not isinstance(raw_orders, list) or not raw_orders:
        return sync_g

    try:
        first_ord = raw_orders[0]
        cur_step = int(first_ord.get("step", 1) or 1)
        base_lvl = int(sync_g.get("base_level", 0) or 0)
        top_ceil = int(sync_g.get("top_ceiling", 0) or 0)
        rem_cnt = int(sync_g.get("remaining_count", len(raw_orders)) or len(raw_orders))
        first_px = float(first_ord.get("target_price", 0.0) or 0.0)
        amt_usdt = float(first_ord.get("amount_usdt", 100.0) or 100.0)
        created_at = str(first_ord.get("created_at", "") or "")
        grid_cfg = trade_config.get(Ticker, {}).get("grid_config", {})
        interval_pct = abs(float(grid_cfg.get(2, {}).get("매수간격", 0.7)))

        if base_lvl > 0 and rem_cnt > 0:
            planned_items = []
            for idx in range(rem_cnt):
                s = cur_step + idx
                lvl = base_lvl - s
                if lvl <= 0 or (top_ceil > 0 and lvl <= top_ceil):
                    break
                est_px = round(first_px * ((1.0 + interval_pct / 100.0) ** idx), 6) if first_px > 0 else 0.0
                planned_items.append((idx, s, lvl, est_px))

            if planned_items:
                min_gap_lvl = min(item[2] for item in planned_items)
                anchor_base = max(0, min_gap_lvl - 1)
                expanded_orders = []
                for idx, s, lvl, est_px in planned_items:
                    compat_step = (lvl - anchor_base) if anchor_base > 0 else s
                    expanded_orders.append({
                        "step": compat_step,
                        "dynamic_step": s,
                        "level": lvl,
                        "grid_level": lvl,
                        "target_price": est_px,
                        "price": est_px,
                        "amount_usdt": amt_usdt,
                        "amount": round(amt_usdt / est_px, 6) if est_px > 0 else 0.0,
                        "created_at": created_at,
                        "time": created_at,
                        "is_dynamic_wait": idx > 0,
                        "note": (
                            f"쿨링 공백 복원 동적 예약 {s}단계 (목표가 {est_px:.4f} USDT)"
                            if idx == 0 else
                            f"쿨링 공백 복원 동적 예약 {s}단계 (직전 체결가 +{interval_pct}% 동적 재조정 대기)"
                        ),
                    })
                sync_g["rebase_level"] = base_lvl
                sync_g["base_level"] = anchor_base
                sync_g["orders"] = expanded_orders
    except Exception as e:
        print(f"[공백예약 대시보드 확장 오류] {e}")

    return sync_g


def 봇_상태_동기화(Ticker: str, 현재가: float = 0.0):
    """EC2 로컬 JSON(쿨링상태, 공백예약, 잔고부족, baseline, 추세라이딩, 구제적립금)과 보유 차수 스냅샷을 구글 시트/대시보드로 동기화"""
    try:
        if sheet_logger is None:
            return
        px_ref = float(현재가) if float(현재가 or 0.0) > 0 else float(_최근_현재가_캐시.get(Ticker, 0.0) or 0.0)
        c_state = 쿨링상태로드(Ticker)
        g_state = _대시보드용_공백예약_확장(Ticker, 공백복원_상태로드(Ticker))
        i_state = _원장_미청산더미_상태생성(Ticker)
        baseline, cycle_count = 총수익_baseline_상태조회(Ticker)
        t_state = 추세라이딩_상태로드(Ticker)
        o_state = 구제적립금_상태로드(Ticker)
        ma_1h_today, ma_1h_prev, rising_1h = 이동평균_조회(Ticker, timeframe=MA_TIMEFRAME)
        exit_line = round(float(ma_1h_today) * (1.0 - float(TREND_EXIT_BUFFER_PCT) / 100.0), 4) if ma_1h_today > 0 else 0.0

        rescue_targets = 구제대상_목록조회(Ticker, None, px_ref) if (OFFSET_RESCUE_ENABLE and px_ref > 0) else []
        next_lvl = 0
        next_buy_px = 0.0
        next_rem_qty = 0.0
        next_full_needed = 0.0
        next_partial_needed = 0.0
        if rescue_targets and px_ref > 0:
            top_t = rescue_targets[0]
            next_lvl = int(top_t["level"])
            next_buy_px = float(top_t["buy_price"])
            next_rem_qty = float(top_t["qty"])
            fee_r = float(trade_config[Ticker]["수수료율"])
            loss_u = next_buy_px - px_ref * (1.0 - fee_r)
            if loss_u > 0:
                next_full_needed = round(next_rem_qty * loss_u, 4)
                min_part_qty = float(MIN_OFFSET_ORDER_USDT) / px_ref
                if next_rem_qty > min_part_qty and (next_rem_qty - min_part_qty) * px_ref >= float(MIN_REMAINING_DUST_USDT) - 1e-6:
                    next_partial_needed = round(min_part_qty * loss_u, 4)

        paused_reason = ""
        if OFFSET_PAUSE_IN_TREND_RIDING and bool(t_state.get("is_riding", False)):
            paused_reason = "TREND_RIDING"
        elif OFFSET_PAUSE_WHEN_GAP_PENDING and bool(g_state.get("orders")):
            paused_reason = "GAP_FULL_DEFERRED"

        state_payload = {
            "symbol": Ticker,
            "buy_cooldown": c_state,
            "gap_orders": g_state,
            "insufficient_funds": i_state,
            "total_profit_baseline": {
                "baseline": baseline,
                "cycle_count": cycle_count
            },
            "offset_rescue": {
                "enabled": bool(OFFSET_RESCUE_ENABLE),
                "trim_mode": str(OFFSET_TRIM_MODE),
                "target_loss_pct": float(OFFSET_TARGET_LOSS_PCT),
                "save_ratio": float(OFFSET_PROFIT_SAVE_RATIO),
                "min_partial_order_usdt": float(MIN_OFFSET_ORDER_USDT),
                "min_remaining_dust_usdt": float(MIN_REMAINING_DUST_USDT),
                "min_full_order_usdt": float(MIN_OFFSET_FULL_ORDER_USDT),
                "offset_pool_usdt": round(float(o_state.get("offset_pool_usdt", 0.0)), 4),
                "total_saved_usdt": round(float(o_state.get("offset_total_saved_usdt", 0.0)), 4),
                "total_used_usdt": round(float(o_state.get("offset_total_used_usdt", 0.0)), 4),
                "partial_count": int(o_state.get("offset_partial_count", 0)),
                "trimmed_count": int(o_state.get("offset_trimmed_count", 0)),
                "target_count": len(rescue_targets),
                "next_target_level": next_lvl,
                "next_target_buy_price": round(next_buy_px, 6),
                "next_target_rem_qty": round(next_rem_qty, 6),
                "next_target_partial_needed_usdt": next_partial_needed,
                "next_target_full_needed_usdt": next_full_needed,
                "paused_reason": paused_reason,
                "reset_on_no_target": bool(OFFSET_RESET_POOL_WHEN_NO_TARGET),
                "reset_on_cycle_clear": bool(OFFSET_RESET_POOL_ON_CYCLE_CLEAR),
            },
            "trend_riding": {
                "active": bool(t_state.get("is_riding", False)),
                "entered_at": float(t_state.get("entered_at", 0.0) or 0.0),
                "timeframe": MA_TIMEFRAME,
                "ma_1h_today": round(float(ma_1h_today), 4),
                "ma_1h_prev": round(float(ma_1h_prev), 4),
                "ma_4h_today": round(float(ma_1h_today), 4),
                "ma_4h_prev": round(float(ma_1h_prev), 4),
                "is_ma_rising": bool(rising_1h),
                "exit_line": exit_line,
                "buffer_pct": float(TREND_EXIT_BUFFER_PCT),
                "sell_mode": TREND_RIDING_SELL_MODE,
                "profit_lock_activate_pct": float(RIDING_PROFIT_LOCK_ACTIVATE_PCT),
                "profit_lock_ratio": float(RIDING_PROFIT_LOCK_RATIO),
                "step_unit_pct": float(RIDING_STEP_UNIT_PCT),
                "step_buffer_pct": float(RIDING_STEP_BUFFER_PCT),
                "trail_stage1_pct": float(TRAIL_STAGE1_PCT),
                "trail_stage2_pct": float(TRAIL_STAGE2_PCT),
                "trail_distance_pct": float(TRAIL_DISTANCE_PCT),
            }
        }
        open_lots = _그리드_열린차수_스냅샷(Ticker, 현재가=px_ref)
        if open_lots is not None:
            state_payload["open_lots"] = open_lots
        try:
            진입보유금_sync, 잔여보유금_sync, 총보유금_sync = 보유금_현황_조회(Ticker)
            bal_payload: Dict[str, Any] = {
                "entry_usdt": round(float(진입보유금_sync), 4),
                "free_usdt": round(float(잔여보유금_sync), 4) if 잔여보유금_sync is not None else None,
                "total_usdt": round(float(총보유금_sync), 4) if 총보유금_sync is not None else None
            }
            if EXTERNAL_RESERVE_ENABLE:
                try:
                    res_sync, res_meta = 외부전략_유보금_조회(
                        Ticker=Ticker, 현재가=px_ref, allow_cache_fallback=True
                    )
                    if res_sync is not None:
                        bal_payload["reserve_usdt"] = round(float(res_sync), 4)
                        bal_payload["reserve_base_invest"] = round(float(res_meta.get("base_invest", 0.0) or 0.0), 4)
                        bal_payload["reserve_multiplier"] = round(float(res_meta.get("applied_multiplier", 1.0) or 1.0), 4)
                        bal_payload["reserve_is_high_drop"] = bool(res_meta.get("is_high_drop", False))
                        bal_payload["reserve_high_40d"] = round(float(res_meta.get("high_40d", 0.0) or 0.0), 4)
                        bal_payload["reserve_drop_pct"] = round(float(res_meta.get("drop_pct", 0.0) or 0.0), 2)
                        if 잔여보유금_sync is not None:
                            bal_payload["effective_free_usdt"] = round(float(잔여보유금_sync) - float(res_sync), 4)
                except Exception:
                    pass
            state_payload["balance"] = bal_payload
        except Exception:
            pass
        sheet_logger.log_bot_state(state_payload, strategy_name="그리드")
    except Exception as e:
        print(f"[봇 상태 동기화 실패] {e}")

def 더미매수_텔레그램알림(
    Ticker: str,
    차수: int,
    현재가: float,
    config: Dict[str, Any],
    총시도수: int,
    buy_type: str = "일반매수",
    status_note: str = "",
    reserve_info: Optional[Dict[str, Any]] = None,
) -> None:
    """
    증거금 부족(또는 타 전략 유보금 보호)으로 실제 매수가 불가능하여 더미 매수로 기록될 때,
    차수당 최초 1회 발송되는 텔레그램 안내 메시지.
    """
    try:
        title_symbol = Ticker.split('/')[0]
        필요금액 = float(config.get("매수금액", 0.0))
        간격 = config.get("매수간격", "")
        btype = 더미_원본유형(buy_type)

        if reserve_info:
            mode_tag = "대폭락" if reserve_info.get("is_high_drop") else "일반"
            mult_u = float(reserve_info.get("applied_multiplier", 1.0) or 1.0)
            reason_tag = "떨사오팔 유보금 보호"
            note_reason_suffix = f"떨사오팔 유보금 보호 ({mode_tag} {mult_u:g}x)"
            free_u = float(reserve_info.get("free_usdt", 0.0) or 0.0)
            res_u = float(reserve_info.get("reserve_usdt", 0.0) or 0.0)
            eff_u = float(reserve_info.get("effective_free", 0.0) or 0.0)
            base_u = float(reserve_info.get("base_invest", 0.0) or 0.0)
            drop_p = float(reserve_info.get("drop_pct", 0.0) or 0.0)
            reserve_line = (
                f"🛡️ *유보금 보호*: `계좌 {free_u:.2f} - 유보 {res_u:.2f}"
                f"({base_u:g}×{mult_u:g}×{EXTERNAL_RESERVE_BUFFER_RATIO:g}, {mode_tag}/40일고점 -{drop_p:.1f}%) "
                f"= 실효 {eff_u:.2f} USDT`\n"
            )
        else:
            reason_tag = "가용 잔고 부족"
            note_reason_suffix = "가용 잔고 부족"
            reserve_line = ""

        if btype == "공백복원예약":
            유형라벨 = "공백 복원 예약 더미"
            조건라벨 = "반등 조건"
            간격_str = "반등 공백 복원 목표가 도달"
            누적라인 = (
                (f"🌪️ *공백 복원 현황*: {status_note}\n" if status_note else "")
                + "ℹ️ *안내*: `공백 복원 예약 더미는 급락 쿨링 집계 제외`\n"
            )
            note_str = f"가상 매수 진입 (공백복원예약 더미) - {note_reason_suffix} ({간격_str})"
        elif btype == "바닥Rebase":
            유형라벨 = "바닥 Rebase 더미"
            조건라벨 = "진입 조건"
            간격_str = "쿨링 해제 Rebase 진입 (무손절 가상 전환)"
            누적라인 = (
                (f"🌪️ *공백 복원 현황*: {status_note}\n" if status_note else "")
                + f"🔢 *최근 {BUY_COOLDOWN_WINDOW_SEC // 60}분 누적*: `{총시도수} / {BUY_COOLDOWN_BUY_COUNT}개` ({BUY_COOLDOWN_BUY_COUNT}개 도달 시 쿨링)\n"
            )
            note_str = f"가상 매수 진입 (바닥Rebase 더미) - {note_reason_suffix} ({간격_str})"
        else:
            유형라벨 = "더미 기록"
            조건라벨 = "하락 조건"
            간격_str = f"직전가 대비 {간격}% 하락 도달" if 간격 else "매수 조건 충족"
            누적라인 = (
                f"🔢 *최근 {BUY_COOLDOWN_WINDOW_SEC // 60}분 누적*: "
                f"`{총시도수} / {BUY_COOLDOWN_BUY_COUNT}개` ({BUY_COOLDOWN_BUY_COUNT}개 도달 시 쿨링)\n"
            )
            note_str = f"가상 매수 진입 (더미 기록) - {note_reason_suffix} ({간격_str})"

        msg = (
            f"⚠️ *[{title_symbol}_그리드롱 가상 매수 진입 ({유형라벨})]* ⚠️\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"🔢 *가상 차수*: `{차수}차` ({유형라벨})\n"
            f"💵 *진입 시세*: `{현재가:.6f} USDT`\n"
            f"💰 *필요 금액*: `{필요금액:.2f} USDT` ({reason_tag})\n"
            f"{reserve_line}"
            f"📉 *{조건라벨}*: `{간격_str}`\n"
            f"{누적라인}"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일실현손익_텔레그램라인(Ticker)}"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
        print(f"📢 [가상 매수 알림 전송] {Ticker} {차수}차 ({btype}) 더미 기록 텔레그램 발송 완료", flush=True)
        # ━━━━━━━━━━━━━━━ [구글 시트 연동 로거] ━━━━━━━━━━━━━━━
        # 가상 매수 진입 기록 전송
        sheet_logger.log_trade(
            action="DUMMY_BUY",
            symbol=Ticker,
            level=f"{차수}차",
            price=현재가,
            amount=(필요금액 / 현재가) if 현재가 > 0 else 0.0,
            is_dummy=True,
            note=note_str
        )
        # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    except Exception as e:
        print(f"⚠️ [가상 매수 텔레그램 발송 실패] {e}", flush=True)


def 더미매도_텔레그램알림(
    Ticker: str,
    차수: int,
    entry_price: float,
    현재가: float,
    config: Dict[str, Any],
    buy_type: str = "일반매수",
    단계_태그: str = ""
) -> None:
    """
    증거금 부족으로 원장에 기록된 더미 매수 차수가 매도 조건에 도달해 청산(수익=0)될 때
    발송되는 텔레그램/시트 안내 메시지.
    """
    try:
        title_symbol = Ticker.split('/')[0]
        매수금액 = float(config.get("매수금액", 0.0))
        try:
            매도수수료율 = float(config.get("수수료율", 0.0006))
        except (TypeError, ValueError):
            매도수수료율 = 0.0006
        if not (0.0 <= 매도수수료율 < 0.05):
            매도수수료율 = 0.0006
        # 대시보드 가상손익 집계용: 가상 수량 및 수수료(매도) 반영 가상 수익률/손익
        가상수량 = (매수금액 / entry_price) if entry_price > 0 else 0.0
        순청산가 = 현재가 * (1.0 - 매도수수료율)
        수익률 = (순청산가 / entry_price - 1.0) * 100.0 if entry_price > 0 else 0.0
        가상손익 = (순청산가 - entry_price) * 가상수량 if entry_price > 0 else 0.0
        btype = 더미_원본유형(buy_type)
        type_desc = f"{btype} 더미 청산" if btype != "일반매수" else "더미 청산"
        tag_desc = f" [{단계_태그}]" if 단계_태그 else ""

        msg = (
            f"📈 *[{title_symbol}_그리드롱 가상 매도 ({type_desc}{tag_desc})]* 📈\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"🔢 *가상 차수*: `{차수}차` ({type_desc}{tag_desc})\n"
            f"💵 *진입 시세*: `{entry_price:.6f} USDT`\n"
            f"🎯 *청산 시세*: `{현재가:.6f} USDT`\n"
            f"✨ *가상 참고 수익률(수수료 반영)*: `{수익률:+.2f}%` (참고 `{가상손익:+.4f} USDT` / 실수익 `0.0000`)\n"
            f"💡 *안내*: 원장 더미 청산 마감 완료 (실거래 손익 0)\n"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일실현손익_텔레그램라인(Ticker)}"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
        print(f"📢 [가상 매도 알림 전송] {Ticker} {차수}차 ({btype}{tag_desc}) 더미 청산 텔레그램 발송 완료", flush=True)
        # ━━━━━━━━━━━━━━━ [구글 시트 연동 로거] ━━━━━━━━━━━━━━━
        # 가상 매도 청산 기록 전송 (실손익 오염 방지를 위해 pnl=0.0, is_dummy=True 전송)
        sheet_logger.log_trade(
            action="DUMMY_SELL",
            symbol=Ticker,
            level=f"{차수}차",
            price=현재가,
            amount=round(가상수량, 6),
            fee=0.0,
            pnl=0.0,
            pnl_pct=round(수익률, 4),
            is_dummy=True,
            note=f"가상 매도 청산 ({type_desc}{tag_desc}) - 진입 {entry_price:.4f} → 청산 {현재가:.4f} | 가상참고 {수익률:+.2f}% ({가상손익:+.4f} USDT)"
        )
        # ━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
    except Exception as e:
        print(f"⚠️ [가상 매도 텔레그램 발송 실패] {e}", flush=True)


def 엑셀_스냅샷_백업(Ticker: str, file_name: str) -> str:
    """리밸런싱 직전 타임스탬프 스냅샷 백업 생성 (데이터 무결성 안전장치)"""
    try:
        if not os.path.exists(file_name):
            return ""
        ts = 지금().strftime("%Y%m%d_%H%M%S")
        base, ext = os.path.splitext(file_name)
        backup_path = f"{base}_backup_{ts}{ext}"
        import shutil
        shutil.copy2(file_name, backup_path)
        print(f"💾 [엑셀 자동 스냅샷 백업 완료] {backup_path}", flush=True)
        return backup_path
    except Exception as e:
        print(f"⚠️ [엑셀 스냅샷 백업 실패] {e}", flush=True)
        return ""

def 쿨링공백복원_실행(
    Ticker: str,
    rebase_px: float,
    rebase_qty: float,
    rebase_cost: float,
    rebase_slip: float
) -> None:
    """
    쿨링 만료 후 하이브리드 Rebase 첫 매수가 체결된 시점에 호출되어,
    직전 체결가와의 공백(Gap)을 산출하고 상위 차수 강제 손절 및 바닥 위 공백 예약 그물을 배치합니다.
    """
    if not GAP_RECONSTRUCTION_ENABLE:
        return

    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)
    미청산 = df[df["매도날짜"].isnull()].copy()

    # 미청산 포지션이 비어있는 경우 (1차수 신규 진입)
    if 미청산.empty:
        new_row = pd.DataFrame([{
            "종목": Ticker, "차수": 1, "매수날짜": 지금(),
            "매수가": rebase_px, "매수수량": rebase_qty, "매수금액": rebase_cost,
            "매수시현재가": rebase_px, "매수슬리피지%": round(rebase_slip, 4), "최고수익률": 0.0,
            "매수유형": "바닥Rebase",
        }])
        df = pd.concat([df, new_row], ignore_index=True)
        매매기록저장(df, file_name)
        return

    # 기존 대기 중인 공백 복원 예약 정보 확인 (이전 공백 예약 차수 반영용)
    prev_gap_state = 공백복원_상태로드(Ticker)
    has_prev_gap, prev_next_gap_lvl, _, _ = 공백복원_예약차수_조회(Ticker)
    prev_rem_count = int(prev_gap_state.get("remaining_count", 0) or 0) if has_prev_gap else 0
    prev_P_prev = float(prev_gap_state.get("prev_price", 0.0) or 0.0) if has_prev_gap else 0.0

    # 1. 직전 체결가 P_prev 확인 (미청산 중 가장 낮은 매수가 = 최하위 차수)
    min_row = 미청산.sort_values(by=["매수가"]).iloc[0]
    P_prev = float(min_row["매수가"])

    # 만약 직전 체결가보다 현재가가 더 높거나 같으면 공백 없음
    if P_prev <= rebase_px:
        max_open_level = max(int(미청산["차수"].max()), prev_next_gap_lvl)
        new_row = pd.DataFrame([{
            "종목": Ticker, "차수": max_open_level + 1, "매수날짜": 지금(),
            "매수가": rebase_px, "매수수량": rebase_qty, "매수금액": rebase_cost,
            "매수시현재가": rebase_px, "매수슬리피지%": round(rebase_slip, 4), "최고수익률": 0.0,
            "매수유형": "바닥Rebase",
        }])
        df = pd.concat([df, new_row], ignore_index=True)
        매매기록저장(df, file_name)
        return

    # 2. 공백률 및 공백 차수 수 N 계산
    Gap_pct = ((P_prev - rebase_px) / P_prev) * 100.0
    grid_cfg = trade_config[Ticker]["grid_config"]
    interval_pct = abs(float(grid_cfg.get(2, {}).get("매수간격", 0.7)))
    N = int(Gap_pct // interval_pct)

    # 공백 차수가 2개 미만이면(단순 1개 차수 하락) 일반 매수로 처리
    if N < 2:
        max_open_level = max(int(미청산["차수"].max()), prev_next_gap_lvl)
        new_row = pd.DataFrame([{
            "종목": Ticker, "차수": max_open_level + 1, "매수날짜": 지금(),
            "매수가": rebase_px, "매수수량": rebase_qty, "매수금액": rebase_cost,
            "매수시현재가": rebase_px, "매수슬리피지%": round(rebase_slip, 4), "최고수익률": 0.0,
            "매수유형": "바닥Rebase",
        }])
        df = pd.concat([df, new_row], ignore_index=True)
        매매기록저장(df, file_name)
        return

    # 3. 공백 복원 계획 차수 수 K_new 결정 (최대 캡 적용, 기존 미소진 예약분은 손절 확정 후 병합)
    K_new = min(N - 1, MAX_GAP_CUT_LEVELS)
    if K_new <= 0:
        max_open_level = max(int(미청산["차수"].max()), prev_next_gap_lvl)
        new_row = pd.DataFrame([{
            "종목": Ticker, "차수": max_open_level + 1, "매수날짜": 지금(),
            "매수가": rebase_px, "매수수량": rebase_qty, "매수금액": rebase_cost,
            "매수시현재가": rebase_px, "매수슬리피지%": round(rebase_slip, 4), "최고수익률": 0.0,
            "매수유형": "바닥Rebase",
        }])
        df = pd.concat([df, new_row], ignore_index=True)
        매매기록저장(df, file_name)
        return
    K_plan = min(K_new + prev_rem_count, MAX_GAP_CUT_LEVELS) if GAP_MERGE_PREV_ORDERS else K_new

    # 4. 자금 충분 조건 및 손절 여부 판정 (GAP_CUT_MODE)
    default_amount = float(trade_config[Ticker]["grid_config"].get(1, {}).get("매수금액", 100.0))
    needed_funds = default_amount * K_plan * GAP_CUT_FUNDS_BUFFER_RATIO
    free_usdt = 거래소_USDT_잔고조회()
    reserve_usdt_gap: Optional[float] = None
    if EXTERNAL_RESERVE_ENABLE:
        reserve_usdt_gap, _ = 외부전략_유보금_조회(
            Ticker=Ticker, 현재가=rebase_px, allow_cache_fallback=True
        )
    avail_for_grid = (
        max(0.0, float(free_usdt) - float(reserve_usdt_gap))
        if (free_usdt is not None and reserve_usdt_gap is not None)
        else free_usdt
    )

    should_cut = True
    cut_decision_reason = ""

    if GAP_CUT_MODE == "NO_CUT_WITH_DUMMY":
        should_cut = False
        if avail_for_grid is not None and default_amount > 0:
            est_real_cnt = int(avail_for_grid // default_amount)
            if avail_for_grid >= needed_funds:
                cut_decision_reason = (
                    f"무손절+더미전환 (실효가용 {avail_for_grid:.2f} >= 필요 {needed_funds:.2f} USDT, 전체 실매수 가능)"
                )
            else:
                cut_decision_reason = (
                    f"무손절+더미전환 (실효가용 {avail_for_grid:.2f} USDT → 약 {est_real_cnt}회 실매수, 부족분 더미 전환)"
                )
        else:
            cut_decision_reason = "무손절+더미전환 모드 (상위 손절 0건 / 부족분 더미 전환)"
    elif GAP_CUT_MODE == "NEVER":
        should_cut = False
        cut_decision_reason = "NEVER 모드 (손절 전면 금지)"
    elif GAP_CUT_MODE == "AUTO_BY_FUNDS":
        if avail_for_grid is not None and avail_for_grid >= needed_funds:
            should_cut = False
            cut_decision_reason = f"실효 가용 잔고 충분 ({avail_for_grid:.2f} >= {needed_funds:.2f} USDT, 손절 스킵)"
        else:
            should_cut = True
            free_str = f"{avail_for_grid:.2f}" if avail_for_grid is not None else "조회불가"
            cut_decision_reason = f"실효 가용 잔고 부족 ({free_str} < {needed_funds:.2f} USDT, 슬롯/증거금 손절)"
    else:  # "ALWAYS"
        should_cut = True
        cut_decision_reason = "ALWAYS 모드 (무조건 손절)"

    cut_indices = []
    cut_levels = []
    total_loss = 0.0
    cut_records: List[Optional[Dict[str, Any]]] = []  # 시트 전송용 손절 체결 (엑셀 저장 후 일괄 전송)
    K_cut = 0

    # 5. 상위 차수 강제 손절 분기 실행 (실매수 포지션만 손절 대상으로 선정)
    if should_cut:
        실매수_미청산 = 미청산[실매수_마스크(미청산)]
        K_cut = min(K_new, len(실매수_미청산))
        if K_cut > 0:
            print(
                f"🌪️ [공백 복원 롤다운 발동] {Ticker} | 직전가={P_prev:.4f} ➔ 체결가={rebase_px:.4f} "
                f"| 공백={Gap_pct:.2f}% ({N}개) | {cut_decision_reason} | 상위 {K_cut}개 손절 청산 개시",
                flush=True
            )
            # 안전장치: 엑셀 자동 스냅샷 백업
            엑셀_스냅샷_백업(Ticker, file_name)

            # 상위 K_cut개 실매수 차수 시장가 강제 손절 (reduceOnly)
            손절대상 = 실매수_미청산.sort_values(by=["매수가"], ascending=False).iloc[:K_cut]
            cut_indices = list(손절대상.index)
            cut_levels = list(손절대상["차수"].values)
            total_cut_qty = float(손절대상["매수수량"].sum())

            sell_px = rebase_px
            sell_qty = 0.0
            try:
                sell_res = bitgetX.create_market_sell_order(
                    symbol=Ticker, amount=total_cut_qty, params={"reduceOnly": True}
                )
                sell_px, sell_qty, sell_cost = 체결가_조회(
                    Ticker, sell_res, fallback_price=rebase_px, fallback_qty=total_cut_qty
                )
            except Exception as e:
                print(f"⚠️ [공백 복원 강제 손절 거래소 주문 실패] {e}", flush=True)
            if sell_qty <= 0:
                # 미체결/주문 실패 시 원장에 손절 기록을 남기지 않음 (유령 청산 방지)
                print(f"⚠️ [공백 복원 강제 손절 미체결] {Ticker} → 손절 기록 생략, 보유분 유지", flush=True)
                cut_indices = []
                K_cut = 0
            elif sell_qty < total_cut_qty * 0.999:
                print(
                    f"⚠️ [공백 복원 강제 손절 부분 체결] {Ticker} 주문 {total_cut_qty} / 체결 {sell_qty} "
                    f"→ 원장은 전량 기록되므로 거래소 포지션과 수량을 확인하세요.",
                    flush=True
                )

            # 엑셀 손절 마감 처리
            _원장_컬럼타입_정규화(df)
            for c_idx in cut_indices:
                b_px = float(df.loc[c_idx, "매수가"])
                b_qty = float(df.loc[c_idx, "매수수량"])
                b_fee = float(df.loc[c_idx, "수수료"]) if pd.notna(df.loc[c_idx, "수수료"]) else 0.0
                pnl = (sell_px - b_px) * b_qty - b_fee
                total_loss += pnl
                cut_level_no = int(df.loc[c_idx, "차수"])  # 재정렬 전(체결 당시) 차수
                df.loc[c_idx, "매도날짜"] = 지금()
                df.loc[c_idx, "매도가"] = sell_px
                df.loc[c_idx, "매도수량"] = b_qty
                df.loc[c_idx, "매도금액"] = sell_px * b_qty
                df.loc[c_idx, "실현손익"] = round(pnl, 4)
                df.loc[c_idx, "수익률"] = round(((sell_px - b_px) / b_px) * 100.0, 4)
                df.loc[c_idx, "청산유형"] = "공백복원손절"
                cut_records.append(_그리드_체결레코드(
                    "SELL", Ticker, cut_level_no, sell_px, b_qty, fee=b_fee, pnl=round(pnl, 4),
                    pnl_pct=round(((sell_px - b_px) / b_px) * 100.0, 4),
                    note="공백 복원 상위 차수 손절", event="GAP_RESTORE_CUT"
                ))
    else:
        print(
            f"🛡️ [공백 복원 무손절 유지] {Ticker} | 직전가={P_prev:.4f} ➔ 체결가={rebase_px:.4f} "
            f"| 공백={Gap_pct:.2f}% ({N}개) | {cut_decision_reason} | 상위 차수 손절 0건 (보유분 100% 보존)",
            flush=True
        )

    # 6. 잔여 미청산 차수 Re-indexing (높은 매수가 순으로 1, 2... M 차수 부여)
    잔여 = df[df["매도날짜"].isnull()].copy()
    잔여_정렬 = 잔여.sort_values(by=["매수가"], ascending=False)
    M = len(잔여_정렬)
    for new_level, (r_idx, _) in enumerate(잔여_정렬.iterrows(), start=1):
        df.loc[r_idx, "차수"] = new_level
    if M > 0:
        P_prev = float(잔여_정렬.iloc[-1]["매수가"])

    # 7. 바닥 Rebase 체결 차수 번호 확정 (M + K_plan + 1 차수)
    if GAP_MERGE_PREV_ORDERS:
        preserved_prev_gap = max(0, prev_rem_count - K_cut)
        K_plan = min(K_new + preserved_prev_gap, MAX_GAP_CUT_LEVELS)
        effective_P_prev = max(P_prev, prev_P_prev) if preserved_prev_gap > 0 else P_prev
    else:
        if has_prev_gap and prev_rem_count > 0:
            print(
                f"ℹ️ [공백 복원 천장 고정] {Ticker} 이전 윗구간 잔여 예약 {prev_rem_count}개 폐기 "
                f"➔ 현재 실제 공백({P_prev:.4f} → {rebase_px:.4f}, {K_new}칸)만 복원",
                flush=True
            )
        K_plan = K_new
        effective_P_prev = P_prev
    rebase_level = M + K_plan + 1
    new_row = pd.DataFrame([{
        "종목": Ticker,
        "차수": rebase_level,
        "매수날짜": 지금(),
        "매수가": rebase_px,
        "매수수량": rebase_qty,
        "매수금액": rebase_cost,
        "매수시현재가": rebase_px,
        "매수슬리피지%": round(rebase_slip, 4),
        "최고수익률": 0.0,
        "매수유형": "바닥Rebase",
    }])
    df = pd.concat([df, new_row], ignore_index=True)
    매매기록저장(df, file_name)

    # 구글 시트 전송: 손절 매도 + 바닥 Rebase 매수 (엑셀 저장 직후, 실패해도 매매 영향 없음)
    cut_records.append(_그리드_체결레코드(
        "BUY", Ticker, rebase_level, rebase_px, rebase_qty,
        pnl=0.0, note=f"바닥 Rebase 매수 (슬리피지 {rebase_slip:+.4f}%)", event="REBASE_BUY"
    ))
    _그리드_체결_일괄전송(cut_records)

    # 8. 바닥 체결가 바로 위 1차 동적 예약 목표가 산출 (effective_P_prev와 0.7% 미만 근접 시 생략)
    first_target = round(rebase_px * (1.0 + interval_pct / 100.0), 6)
    safety_ceiling = effective_P_prev * (1.0 - interval_pct / 100.0) if effective_P_prev > 0 else 0.0

    orders = []
    remaining_count = 0
    if effective_P_prev > 0 and first_target >= safety_ceiling:
        print(
            f"⚠️ [공백 복원] 첫 예약 목표가({first_target:.4f})가 기준가({effective_P_prev:.4f})와 {interval_pct}% 이내로 근접하여 예약 배치 생략",
            flush=True
        )
    else:
        orders.append({
            "step": 1,
            "level": rebase_level - 1,
            "target_price": first_target,
            "amount_usdt": default_amount,
            "created_at": 지금().strftime("%Y-%m-%d %H:%M:%S")
        })
        remaining_count = K_plan

    공백복원_상태저장(Ticker, {
        "orders": orders,
        "remaining_count": remaining_count,
        "total_planned": K_plan,
        "last_rebalance": 지금().strftime("%Y-%m-%d %H:%M:%S"),
        "base_price": rebase_px,
        "base_level": rebase_level,
        "top_ceiling": M,
        "prev_price": effective_P_prev,
        "gap_pct": round(Gap_pct, 4)
    })

    # 9. 텔레그램 종합 리포트 발송
    try:
        title_sym = Ticker.split("/")[0]
        if cut_levels:
            cut_str = ", ".join([f"{lvl}차" for lvl in cut_levels])
            cut_line = f"✂️ *상위 손절 마감*: `{len(cut_levels)}개` (`{cut_str}`)\n💰 *확정 손실*: `{total_loss:+.4f} USDT`\n"
            action_title = "쿨링 공백 복원 롤다운 완료"
        else:
            cut_line = f"🛡️ *상위 손절*: `0개` ({cut_decision_reason})\n💰 *확정 손실*: `0.0000 USDT`\n"
            action_title = "쿨링 공백 복원 예약망 가동(무손절)"

        free_disp = f"`{free_usdt:.2f} USDT`" if free_usdt is not None else "`조회불가`"
        if free_usdt is not None and reserve_usdt_gap is not None and avail_for_grid is not None:
            free_disp = (
                f"`실효 {avail_for_grid:.2f} USDT` "
                f"(계좌 `{free_usdt:.2f}` - 유보 `{reserve_usdt_gap:.2f}`)"
            )
        if GAP_CUT_MODE == "NO_CUT_WITH_DUMMY" and avail_for_grid is not None and default_amount > 0:
            est_real_cnt = int(avail_for_grid // default_amount)
            funds_line = (
                f"💵 *가용 잔고*: {free_disp} (전체 필요 `{needed_funds:.2f} USDT` / "
                f"현 잔고 약 `{est_real_cnt}회` 실매수 · 부족분 더미)\n"
            )
        else:
            funds_line = f"💵 *가용 잔고*: {free_disp} (필요 `{needed_funds:.2f} USDT`)\n"

        if orders:
            targets_str = f"   · 1차 동적 예약가: `{first_target:.4f} USDT` (체결 시 실체결가 +{interval_pct}% 자동 재조정 / 총 {K_plan}회 한도)"
        else:
            targets_str = "   · 기준가 근접으로 예약 생략 (안전 종료)"

        당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)
        msg = (
            f"🌪️ *[{title_sym}_{action_title}]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"📉 *공백 발생*: `{Gap_pct:.2f}%` (추정 공백 `{N}개 차수`)\n"
            f"{funds_line}"
            f"{cut_line}"
            f"🔄 *잔여 차수 유지*: `1차 ~ {M}차` (총 {M}개 보유)\n"
            f"⚓ *바닥 Rebase 체결*: `{rebase_level}차` (`{rebase_px:.4f} USDT`)\n"
            f"🕸️ *공백 복원 동적 예약 ({len(orders)}개 대기)*:\n{targets_str}\n"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일손익라인}"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
    except Exception as e:
        print(f"⚠️ [공백 복원 텔레그램 발송 실패] {e}", flush=True)

    if not orders:
        공백복원_종료_미매도차수_점검(Ticker, 사유="바닥 목표가가 기준가에 근접하여 예약 배치 생략 (안전 종료)", 현재가=rebase_px)

def 공백복원_종료_미매도차수_점검(Ticker: str, 사유: str, 현재가: float = 0.0) -> None:
    """
    공백 복원 세션이 종료(완료 또는 취소/만료)될 때 호출되어:
    1) 엑셀 스냅샷 백업
    2) 미청산(미매도) 포지션을 매수가 내림차순(높은 가격 ➔ 낮은 가격)으로 정렬
    3) 중간 결번(Gap)이 있는 경우 1차부터 N차까지 빈틈없이 압축 재정렬(Normalization)
    4) 비트겟 거래소 실제 롱 포지션 수량과 엑셀 미매도 총 수량 1:1 정합성 대조
    5) 가격 역전(Price Inversion) 무결성 검증
    6) 최하위 N차 기준 다음 신규 하락 매수 목표가(N+1차) 산출
    7) 공백 복원 상태 완전 초기화 (공백복원_상태클리어)
    8) 텔레그램 종합 점검 리포트 발송
    """
    try:
        file_name = trade_config[Ticker]["file_name"]
        엑셀_스냅샷_백업(Ticker, file_name)
        df = 매매기록불러오기(file_name)
        미청산 = df[df["매도날짜"].isnull()].copy()

        if 미청산.empty:
            공백복원_상태클리어(Ticker)
            print(f"ℹ️ [미매도 차수 점검] {Ticker} 미청산 포지션 없음", flush=True)
            return

        # 1) 매수가 내림차순 정렬 (높은 가격 -> 낮은 가격)
        미청산_정렬 = 미청산.sort_values(by=["매수가"], ascending=False)
        old_levels = list(미청산_정렬["차수"].values)
        total_open = len(미청산_정렬)
        target_levels = list(range(1, total_open + 1))

        reindexed = False
        if old_levels != target_levels:
            # 결번 또는 불일치 발견 ➔ 1부터 N까지 압축 재정렬
            for new_level, (r_idx, _) in enumerate(미청산_정렬.iterrows(), start=1):
                df.loc[r_idx, "차수"] = new_level
            매매기록저장(df, file_name)
            reindexed = True
            reindex_desc = f"`{old_levels[0]}~{old_levels[-1]}차` ({len(old_levels)}개) ➔ `1차 ~ {total_open}차` 결번 압축 정규화 완료"
        else:
            reindex_desc = f"`1차 ~ {total_open}차` (결번 없이 완벽 연속)"

        # 2) 가격 역전(Price Inversion) 검증
        prices = list(미청산_정렬["매수가"].values)
        is_price_ordered = all(prices[i] >= prices[i + 1] for i in range(len(prices) - 1))
        price_order_str = "✅ 가격 내림차순 정합성 100% 정상" if is_price_ordered else "⚠️ 가격 역전 감지 (확인 필요)"

        # 3) 비트겟 거래소 실제 롱 포지션 수량 대조 (더미 행은 수량 0이므로 실매수 행만 합산)
        실매수_미청산 = 미청산_정렬[실매수_마스크(미청산_정렬)]
        real_open_cnt = int(len(실매수_미청산))
        dummy_open_cnt = int(total_open - real_open_cnt)
        open_cnt_desc = (
            f"총 {total_open}개 포지션 (실보유 {real_open_cnt}개 + 더미 {dummy_open_cnt}개)"
            if dummy_open_cnt > 0 else
            f"총 {total_open}개 포지션"
        )
        excel_total_qty = float(pd.to_numeric(실매수_미청산["매수수량"], errors="coerce").fillna(0.0).sum())
        exchange_pos = 현재_롱포지션_현황_조회(Ticker)
        exchange_qty = float(exchange_pos.get("contracts", 0.0) or 0.0) if exchange_pos else 0.0
        qty_diff = abs(excel_total_qty - exchange_qty)
        qty_match_str = (
            f"✅ 거래소 실포지션(`{exchange_qty}`)과 엑셀 수량(`{excel_total_qty:.4f}`) 100% 일치"
            if qty_diff < 0.0001 else
            f"⚠️ 거래소 수량(`{exchange_qty}`) vs 엑셀 수량(`{excel_total_qty:.4f}`) 차이({qty_diff:.4f})"
        )

        # 4) 최하위 N차 기준 다음 신규 하락 매수 목표가(N+1차) 산출
        lowest_px = float(prices[-1])
        next_level = total_open + 1
        grid_cfg = trade_config[Ticker]["grid_config"]
        next_cfg = grid_cfg.get(next_level, grid_cfg.get(2, {}))
        next_interval = abs(float(next_cfg.get("매수간격", 0.7)))
        next_buy_target = lowest_px * (1.0 - next_interval / 100.0)

        # 5) 공백 복원 상태 완전 클리어
        공백복원_상태클리어(Ticker)

        # 6) 콘솔 및 텔레그램 종합 점검 리포트 발송
        title_sym = Ticker.split("/")[0]
        print(
            f"🔍 [공백 복원 종료 미매도 차수 점검] {Ticker} | 사유: {사유} | "
            f"보유: {open_cnt_desc} | {reindex_desc} | {qty_match_str}",
            flush=True
        )

        msg = (
            f"🔍 *[{title_sym}_공백 복원 종료 및 미매도 차수 점검]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"📌 *종료 사유*: {사유}\n"
            f"🔢 *미매도 차수*: `1차 ~ {total_open}차` ({open_cnt_desc})\n"
            f"🔄 *차수 정규화*: {reindex_desc}\n"
            f"⚖️ *거래소 대조*: {qty_match_str}\n"
            f"📐 *가격 정합성*: {price_order_str}\n"
            f"⚓ *최하위 보유가*: `{lowest_px:.4f} USDT` ({total_open}차)\n"
            f"🔜 *다음 매수 대기*: `{next_level}차` (`{next_buy_target:.4f} USDT`, -{next_interval:.2f}%)\n"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
    except Exception as e:
        print(f"⚠️ [미매도 차수 점검 실행 실패] {e}", flush=True)


def 비상_증거금확보_쿨링공백복원_실행(
    Ticker: str,
    현재가: float,
    차수: int,
    config: Dict[str, Any],
    rebase_mode: str
) -> bool:
    """
    [v2.4 비상 증거금 부족 자가 치유(Self-Healing) 롤다운 실행 함수]
    - 하이브리드 Rebase 반등 시점에 가용 잔고/증거금이 부족하여 바닥 매수가 불가능한 경우 호출됨.
    - 1단계: 현재가(P_virtual)를 가상 기준가로 삼아 공백 N 및 필요 손절 개수 K를 사전에 100% 정밀 계산.
             * N < 2 인 경우 K = 0 (과잉 손절 완벽 차단, 불필요한 실현 손실 방지).
    - 2단계: K >= 1 인 경우, 상위 K개 물량을 즉시 시장가 선(先) 손절(reduceOnly)하여 증거금 환급 & 유동성 확보.
    - 3단계: 환급된 현금으로 바닥 Rebase 실제 시장가 매수 체결.
    - 4단계: 실제 체결가(P_real_fill) 기준으로 첫 동적 예약 매수가(+0.7%) 재산출 및 배치.
    - 5단계: 잔여 차수 재배치(1~M) 및 텔레그램 종합 알림 발송.
    """
    if not GAP_RECONSTRUCTION_ENABLE:
        return False

    if GAP_CUT_MODE in ("NO_CUT_WITH_DUMMY", "NEVER"):
        print(f"ℹ️ [비상 롤다운 스킵] {Ticker} GAP_CUT_MODE='{GAP_CUT_MODE}' (상위 손절 금지) 설정으로 선손절 생략", flush=True)
        return False

    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)
    미청산 = df[df["매도날짜"].isnull()].copy()

    if 미청산.empty:
        print(f"⚠️ [비상 롤다운] {Ticker} 미청산 포지션이 없어 손절 불가", flush=True)
        return False

    # 기존 대기 중인 공백 복원 예약 정보 확인 (이전 공백 예약 차수 반영용)
    prev_gap_state = 공백복원_상태로드(Ticker)
    has_prev_gap, _, _, _ = 공백복원_예약차수_조회(Ticker)
    prev_rem_count = int(prev_gap_state.get("remaining_count", 0) or 0) if has_prev_gap else 0
    prev_P_prev = float(prev_gap_state.get("prev_price", 0.0) or 0.0) if has_prev_gap else 0.0

    # 1. 쿨링 전 마지막 체결가 P_prev 확인 (미청산 중 가장 낮은 매수가 = 최하위 차수)
    min_row = 미청산.sort_values(by=["매수가"]).iloc[0]
    P_prev = float(min_row["매수가"])

    # 가상 바닥 기준가 P_virtual = 현재가
    P_virtual = float(현재가)
    if P_prev <= P_virtual:
        print(f"⚠️ [비상 롤다운] 직전가({P_prev:.4f}) <= 현재가({P_virtual:.4f}): 공백 없음 (손절 취소)", flush=True)
        return False

    # 2. 공백률 및 공백 차수 수 N 사전 계산
    Gap_pct = ((P_prev - P_virtual) / P_prev) * 100.0
    grid_cfg = trade_config[Ticker]["grid_config"]
    interval_pct = abs(float(grid_cfg.get(2, {}).get("매수간격", 0.7)))
    N = int(Gap_pct // interval_pct)

    # ⭐ 핵심 원칙: 공백 차수가 2개 미만이면(단순 1칸 하락) 손절 개수 K = 0 (과잉 손절 방지!)
    if N < 2:
        print(
            f"ℹ️ [비상 롤다운 스킵] {Ticker} 공백 {Gap_pct:.2f}% (N={N} < 2, 단순 하락): 과잉 손절 방지를 위해 손절 0개 적용",
            flush=True
        )
        return False

    # 3. 필요 손절 차수 수 K 결정 (실매수 포지션만 대상, 최대 캡 적용)
    실매수_미청산 = 미청산[실매수_마스크(미청산)]
    K = min(N - 1, MAX_GAP_CUT_LEVELS, len(실매수_미청산))
    if K <= 0:
        print(f"ℹ️ [비상 롤다운 스킵] 손절 대상 실포지션 수량 0개 (K={K})", flush=True)
        return False

    print(
        f"🚨 [비상 증거금 자가치유 롤다운 개시] {Ticker} | 가상기준가={P_virtual:.4f} | 직전가={P_prev:.4f} "
        f"| 공백={Gap_pct:.2f}% ({N}개) | 상위 {K}개 선(先) 손절을 통한 증거금 확보 시작",
        flush=True
    )

    # 4. 안전장치: 엑셀 자동 스냅샷 백업
    엑셀_스냅샷_백업(Ticker, file_name)

    # 5. [선(先) 손절] 상위 K개 실매수 차수 시장가 강제 손절 (reduceOnly)
    손절대상 = 실매수_미청산.sort_values(by=["매수가"], ascending=False).iloc[:K]
    cut_indices = list(손절대상.index)
    cut_levels = list(손절대상["차수"].values)
    total_cut_qty = float(손절대상["매수수량"].sum())

    sell_px = P_virtual
    sell_qty = 0.0
    try:
        sell_res = bitgetX.create_market_sell_order(
            symbol=Ticker, amount=total_cut_qty, params={"reduceOnly": True}
        )
        sell_px, sell_qty, sell_cost = 체결가_조회(
            Ticker, sell_res, fallback_price=P_virtual, fallback_qty=total_cut_qty
        )
    except Exception as e:
        print(f"⚠️ [비상 롤다운 강제 손절 거래소 주문 실패] {e}", flush=True)
    if sell_qty <= 0:
        # 미체결/주문 실패 시 손절·바닥 매수를 모두 중단 (유령 청산 방지)
        print(f"⚠️ [비상 롤다운 중단] {Ticker} 선손절 미체결 → 원장 변경 없음", flush=True)
        return False
    if sell_qty < total_cut_qty * 0.999:
        print(
            f"⚠️ [비상 롤다운 선손절 부분 체결] {Ticker} 주문 {total_cut_qty} / 체결 {sell_qty} "
            f"→ 원장은 전량 기록되므로 거래소 포지션과 수량을 확인하세요.",
            flush=True
        )

    # 엑셀 손절 마감 처리
    _원장_컬럼타입_정규화(df)
    total_loss = 0.0
    cut_records: List[Optional[Dict[str, Any]]] = []  # 시트 전송용 손절 체결
    for c_idx in cut_indices:
        b_px = float(df.loc[c_idx, "매수가"])
        b_qty = float(df.loc[c_idx, "매수수량"])
        b_fee = float(df.loc[c_idx, "수수료"]) if pd.notna(df.loc[c_idx, "수수료"]) else 0.0
        pnl = (sell_px - b_px) * b_qty - b_fee
        total_loss += pnl
        cut_records.append(_그리드_체결레코드(
            "SELL", Ticker, int(df.loc[c_idx, "차수"]), sell_px, b_qty, fee=b_fee, pnl=round(pnl, 4),
            pnl_pct=round(((sell_px - b_px) / b_px) * 100.0, 4),
            note="증거금 고갈 비상 롤다운 손절", event="GAP_RESTORE_CUT"
        ))
        df.loc[c_idx, "매도날짜"] = 지금()
        df.loc[c_idx, "매도가"] = sell_px
        df.loc[c_idx, "매도수량"] = b_qty
        df.loc[c_idx, "매도금액"] = sell_px * b_qty
        df.loc[c_idx, "실현손익"] = round(pnl, 4)
        df.loc[c_idx, "수익률"] = round(((sell_px - b_px) / b_px) * 100.0, 4)
        df.loc[c_idx, "청산유형"] = "공백복원손절"

    # 손절 후 원장 저장 (손절 확정)
    매매기록저장(df, file_name)
    _그리드_체결_일괄전송(cut_records)  # 손절 체결을 시트로 즉시 전송 (이후 단계가 실패해도 손절 기록 보존)
    time.sleep(0.5)

    # 6. [후(後) 실체결] 손절로 확보된 가용 현금/증거금으로 바닥 Rebase 실제 시장가 매수
    수량 = USDT금액을_수량으로변환(Ticker, float(config["매수금액"]), 현재가)
    if 수량 == 0.0:
        print(f"🚫 [비상 롤다운] 매수 최소 수량 미만", flush=True)
        return False

    실제체결가 = float(현재가)
    실제체결수량 = 수량
    실제체결금액 = 수량 * 실제체결가
    매수슬리피지 = 0.0

    try:
        buy_res = bitgetX.create_market_buy_order(
            symbol=Ticker, amount=수량, params={"reduceOnly": False}
        )
        실제체결가, 실제체결수량, 실제체결금액 = 체결가_조회(
            Ticker, buy_res, fallback_price=현재가, fallback_qty=수량
        )
        매수슬리피지 = 슬리피지_계산(현재가, 실제체결가)
    except Exception as e:
        print(f"⚠️ [비상 롤다운 바닥 매수 주문 실패] {e}", flush=True)
        실제체결수량 = 0.0
    if 실제체결수량 <= 0:
        # 미체결 매수는 원장에 기록하지 않음 (선손절 기록은 이미 저장됨)
        print(f"⚠️ [비상 롤다운 바닥 매수 미체결] {Ticker} → Rebase 매수 기록 생략", flush=True)
        return False

    # 7. 잔여 미청산 차수 Re-indexing (높은 매수가 순으로 1, 2... M 차수 부여)
    잔여 = df[df["매도날짜"].isnull()].copy()
    잔여_정렬 = 잔여.sort_values(by=["매수가"], ascending=False)
    M = len(잔여_정렬)
    for new_level, (r_idx, _) in enumerate(잔여_정렬.iterrows(), start=1):
        df.loc[r_idx, "차수"] = new_level
    if M > 0:
        P_prev = float(잔여_정렬.iloc[-1]["매수가"])

    # 8. 바닥 Rebase 체결 차수 번호 확정 (M + total_K_plan + 1 차수)
    if GAP_MERGE_PREV_ORDERS:
        preserved_prev_gap = max(0, prev_rem_count - K)
        total_K_plan = min(K + preserved_prev_gap, MAX_GAP_CUT_LEVELS)
        effective_P_prev = max(P_prev, prev_P_prev) if preserved_prev_gap > 0 else P_prev
    else:
        if has_prev_gap and prev_rem_count > 0:
            print(
                f"ℹ️ [비상 롤다운 천장 고정] {Ticker} 이전 윗구간 잔여 예약 {prev_rem_count}개 폐기 "
                f"➔ 현재 실제 공백({P_prev:.4f} → {실제체결가:.4f}, {K}칸)만 복원",
                flush=True
            )
        total_K_plan = K
        effective_P_prev = P_prev
    rebase_level = M + total_K_plan + 1
    new_row = pd.DataFrame([{
        "종목": Ticker,
        "차수": rebase_level,
        "매수날짜": 지금(),
        "매수가": 실제체결가,
        "매수수량": 실제체결수량,
        "매수금액": 실제체결금액,
        "매수시현재가": 현재가,
        "매수슬리피지%": round(매수슬리피지, 4),
        "최고수익률": 0.0,
        "매수유형": "바닥Rebase",
    }])
    df = pd.concat([df, new_row], ignore_index=True)
    매매기록저장(df, file_name)

    # 구글 시트 전송: 바닥 Rebase 실체결 매수
    _그리드_체결_일괄전송([_그리드_체결레코드(
        "BUY", Ticker, rebase_level, 실제체결가, 실제체결수량,
        pnl=0.0, note=f"비상 롤다운 바닥 Rebase 매수 (슬리피지 {매수슬리피지:+.4f}%)", event="REBASE_BUY"
    )])

    # 9. 바닥 실제체결가(P_real_fill) 기준 동적 예약 목표가 산출 (+0.7%)
    default_amount = float(trade_config[Ticker]["grid_config"].get(1, {}).get("매수금액", 100.0))
    first_target = round(실제체결가 * (1.0 + interval_pct / 100.0), 6)
    safety_ceiling = effective_P_prev * (1.0 - interval_pct / 100.0) if effective_P_prev > 0 else 0.0

    orders = []
    remaining_count = 0
    if effective_P_prev > 0 and first_target >= safety_ceiling:
        print(
            f"⚠️ [비상 롤다운] 첫 예약 목표가({first_target:.4f})가 기준가({effective_P_prev:.4f})와 {interval_pct}% 이내로 근접하여 예약 배치 생략",
            flush=True
        )
    else:
        orders.append({
            "step": 1,
            "level": rebase_level - 1,
            "target_price": first_target,
            "amount_usdt": default_amount,
            "created_at": 지금().strftime("%Y-%m-%d %H:%M:%S")
        })
        remaining_count = total_K_plan

    공백복원_상태저장(Ticker, {
        "orders": orders,
        "remaining_count": remaining_count,
        "total_planned": total_K_plan,
        "last_rebalance": 지금().strftime("%Y-%m-%d %H:%M:%S"),
        "base_price": 실제체결가,
        "base_level": rebase_level,
        "top_ceiling": M,
        "prev_price": effective_P_prev,
        "gap_pct": round(Gap_pct, 4)
    })

    # 상태 클리어
    쿨링_rebase_클리어(Ticker)

    # 10. 텔레그램 종합 리포트 발송
    try:
        title_sym = Ticker.split("/")[0]
        cut_str = ", ".join([f"{lvl}차" for lvl in cut_levels])
        if orders:
            targets_str = f"   · 1차 동적 예약가: `{first_target:.4f} USDT` (실체결가 기준 +{interval_pct}% 동적 산출 / 총 {K}회 한도)"
        else:
            targets_str = "   · 기준가 근접으로 예약 생략 (안전 종료)"
        당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)
        msg = (
            f"🌪️ *[{title_sym}_비상 자가치유 롤다운 완료]* 🛡️\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"💡 *유형*: 증거금 고갈 비상 자가치유 (선 손절 ➔ 증거금 확보 ➔ Rebase 실체결)\n"
            f"📉 *공백 발생*: `{Gap_pct:.2f}%` (추정 공백 `{N}개 차수`)\n"
            f"✂️ *상위 선(先)손절*: `{len(cut_levels)}개` (`{cut_str}`)\n"
            f"💰 *확정 손실*: `{total_loss:+.4f} USDT`\n"
            f"🔄 *잔여 차수 재배치*: `1차 ~ {M}차` (총 {M}개 승계)\n"
            f"⚓ *바닥 Rebase 실체결*: `{rebase_level}차` (`{실제체결가:.4f} USDT`, 슬립 `{매수슬리피지:+.4f}%`)\n"
            f"🕸️ *공백 복원 동적 예약 ({len(orders)}개 대기)*:\n{targets_str}\n"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일손익라인}"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
    except Exception as e:
        print(f"⚠️ [비상 롤다운 텔레그램 발송 실패] {e}", flush=True)

    if not orders:
        공백복원_종료_미매도차수_점검(Ticker, 사유="바닥 목표가가 기준가에 근접하여 예약 배치 생략 (안전 종료)", 현재가=실제체결가)

    return True


def _가상_rebase_공백복원_처리(
    Ticker: str,
    현재가: float,
    차수: int,
    config: Dict[str, Any],
    rebase_mode: str = "",
    reserve_info: Optional[Dict[str, Any]] = None,
) -> None:
    """
    [v3.0 단일 원장 통합 - 무손절 가상 Rebase 처리]
    - 완전 잔고 고갈 상태에서 쿨링 해제 Rebase에 진입할 때, 상위 차수 선손절 없이:
      1) 쿨링_rebase_클리어()를 즉시 호출해 다음 폴링의 1초 무한 API 재시도를 차단
      2) 공백 N >= 2 이면 기존 미청산 1~M 재정렬 후 바닥 Rebase 더미 원장 기록 + 공백 예약망 배치
      3) 공백 N < 2 이면 일반 더미 매수로 원장 기록 (단, 1차는 원장 미기록 스킵)
    """
    쿨링_rebase_클리어(Ticker)

    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)
    미청산 = df[df["매도날짜"].isnull()].copy() if (df is not None and not df.empty) else pd.DataFrame()
    grid_cfg = trade_config[Ticker]["grid_config"]
    interval_pct = abs(float(grid_cfg.get(2, {}).get("매수간격", 0.7)))
    default_amount = float(grid_cfg.get(1, {}).get("매수금액", 100.0))

    if GAP_RECONSTRUCTION_ENABLE and not 미청산.empty and 현재가 > 0:
        min_row = 미청산.sort_values(by=["매수가"]).iloc[0]
        P_prev = float(min_row["매수가"])
        if P_prev > 현재가:
            Gap_pct = ((P_prev - 현재가) / P_prev) * 100.0
            N = int(Gap_pct // interval_pct) if interval_pct > 0 else 0
            if N >= 2:
                prev_gap_state = 공백복원_상태로드(Ticker)
                has_prev_gap, _, _, _ = 공백복원_예약차수_조회(Ticker)
                prev_rem_count = int(prev_gap_state.get("remaining_count", 0) or 0) if has_prev_gap else 0
                prev_P_prev = float(prev_gap_state.get("prev_price", 0.0) or 0.0) if has_prev_gap else 0.0

                K_new = min(N - 1, MAX_GAP_CUT_LEVELS)

                # 기존 미청산 차수(실매수+더미) Re-indexing (높은 매수가 순 1..M)
                미청산_정렬 = 미청산.sort_values(by=["매수가"], ascending=False)
                M = len(미청산_정렬)
                for new_level, (r_idx, _) in enumerate(미청산_정렬.iterrows(), start=1):
                    df.loc[r_idx, "차수"] = new_level
                if M > 0:
                    P_prev = float(미청산_정렬.iloc[-1]["매수가"])

                if GAP_MERGE_PREV_ORDERS:
                    K_plan = min(K_new + prev_rem_count, MAX_GAP_CUT_LEVELS)
                    effective_P_prev = max(P_prev, prev_P_prev) if prev_rem_count > 0 else P_prev
                else:
                    if has_prev_gap and prev_rem_count > 0:
                        print(
                            f"ℹ️ [무손절 가상 Rebase 천장 고정] {Ticker} 이전 윗구간 잔여 예약 {prev_rem_count}개 폐기 "
                            f"➔ 현재 실제 공백({P_prev:.4f} → {현재가:.4f}, {K_new}칸)만 복원",
                            flush=True
                        )
                    K_plan = K_new
                    effective_P_prev = P_prev
                rebase_level = M + K_plan + 1

                df, is_new_dummy = _더미매수_원장추가(
                    df, file_name, Ticker, rebase_level, float(현재가), buy_type="바닥Rebase"
                )

                first_target = round(float(현재가) * (1.0 + interval_pct / 100.0), 6)
                safety_ceiling = effective_P_prev * (1.0 - interval_pct / 100.0) if effective_P_prev > 0 else 0.0
                orders = []
                remaining_count = 0
                if effective_P_prev > 0 and first_target >= safety_ceiling:
                    status_note = f"기준가(`{effective_P_prev:.4f}`) 근접으로 공백 예약 생략"
                else:
                    orders.append({
                        "step": 1,
                        "level": rebase_level - 1,
                        "target_price": first_target,
                        "amount_usdt": default_amount,
                        "created_at": 지금().strftime("%Y-%m-%d %H:%M:%S")
                    })
                    remaining_count = K_plan
                    status_note = f"1차 동적 예약가 `{first_target:.4f} USDT` (총 {K_plan}회 한도, 잔고 회복 시 실매수 자동 복귀)"

                공백복원_상태저장(Ticker, {
                    "orders": orders,
                    "remaining_count": remaining_count,
                    "total_planned": K_plan,
                    "last_rebalance": 지금().strftime("%Y-%m-%d %H:%M:%S"),
                    "base_price": float(현재가),
                    "base_level": rebase_level,
                    "top_ceiling": M,
                    "prev_price": effective_P_prev,
                    "gap_pct": round(Gap_pct, 4)
                })

                총시도수 = 최근매수횟수(df, BUY_COOLDOWN_WINDOW_SEC)
                if is_new_dummy:
                    더미매수_텔레그램알림(
                        Ticker, rebase_level, float(현재가), config, 총시도수,
                        buy_type="바닥Rebase", status_note=status_note, reserve_info=reserve_info
                    )
                봇_상태_동기화(Ticker, 현재가=float(현재가))
                print(
                    f"🛡️ [무손절 가상 Rebase] {Ticker} | 바닥가={현재가:.4f} ({rebase_level}차 더미) | "
                    f"상위 손절 0건 | {status_note}",
                    flush=True
                )
                return

    # 공백 2칸 미만 또는 미청산 없음: 1차는 원장 미기록 스킵, 2차+는 일반 더미 매수로 원장 기록
    if int(차수) == 1:
        now_ts = time.time()
        if now_ts - _last_level1_insufficient_ts.get(Ticker, 0.0) >= 60.0:
            _last_level1_insufficient_ts[Ticker] = now_ts
            skip_tag = "유보금 보호" if reserve_info else "잔고 부족"
            print(f"⚠️ [1차 Rebase {skip_tag} - 원장 미기록 스킵] {Ticker} (잔고 확보 시 즉시 1차 진입)", flush=True)
        return

    df, is_new_dummy = _더미매수_원장추가(
        df, file_name, Ticker, 차수, float(현재가), buy_type="일반매수"
    )
    총시도수 = 최근매수횟수(df, BUY_COOLDOWN_WINDOW_SEC)
    if is_new_dummy:
        더미매수_텔레그램알림(
            Ticker, 차수, float(현재가), config, 총시도수,
            buy_type="일반매수", reserve_info=reserve_info
        )
        봇_상태_동기화(Ticker, 현재가=float(현재가))


def _공백복원_차수배정(
    Ticker: str,
    df: pd.DataFrame,
    state: Dict[str, Any],
    target_order: Dict[str, Any],
) -> int:
    """공백 예약 매수 차수 배정 (원장 내 실매수+더미 미청산 차수 충돌 회피)"""
    rebase_level = int(state.get("base_level", 25))
    current_step = int(target_order.get("step", 1))
    assigned_level = int(target_order.get("level", rebase_level - current_step) or (rebase_level - current_step))

    occupied = (
        set(int(x) for x in df[df["매도날짜"].isnull()]["차수"].dropna())
        if (df is not None and not df.empty)
        else set()
    )

    if assigned_level in occupied:
        top_ceil = int(state.get("top_ceiling", 0) or 0)
        candidate = assigned_level - 1
        while candidate > top_ceil and candidate in occupied:
            candidate -= 1
        if candidate > top_ceil and candidate >= 1:
            assigned_level = candidate
    return assigned_level


def _공백복원_다음예약_전진(
    Ticker: str,
    state: Dict[str, Any],
    기준체결가: float,
    current_step: int,
    rebase_level: int,
    amount_usdt: float,
    P_prev: float,
    interval_pct: float
) -> Tuple[str, bool, str]:
    """실체결 또는 더미 전환 직후 다음 동적 예약 목표가(+interval_pct%) 계산 및 상태 저장"""
    rem_count = int(state.get("remaining_count", 1)) - 1
    next_orders = []
    status_note = ""
    session_ended = False
    end_reason = ""

    if rem_count > 0:
        next_target = round(기준체결가 * (1.0 + interval_pct / 100.0), 6)
        safety_ceiling = P_prev * (1.0 - interval_pct / 100.0) if P_prev > 0 else 0.0

        # 다음 목표가가 쿨링 전 마지막 매수가(P_prev)와 interval_pct% 이내로 좁혀지면 잔여 예약 전량 취소
        if P_prev > 0 and next_target >= safety_ceiling:
            status_note = (
                f"🛑 다음 예약가(`{next_target:.4f}`)가 기준가(`{P_prev:.4f}`)와 "
                f"`{interval_pct}%` 이내로 근접하여 잔여 예약 `{rem_count}개` 자동 취소 (공백 복원 정상 종료)"
            )
            session_ended = True
            end_reason = status_note
            rem_count = 0
            next_orders = []
            print(
                f"🛑 [공백 복원 자동 취소] {Ticker} 다음 목표가({next_target:.4f})가 기준가({P_prev:.4f})에 {interval_pct}% 이내 근접 ➔ 잔여 예약 전량 취소",
                flush=True
            )
        else:
            next_orders = [{
                "step": current_step + 1,
                "level": rebase_level - (current_step + 1),
                "target_price": next_target,
                "amount_usdt": amount_usdt,
                "created_at": 지금().strftime("%Y-%m-%d %H:%M:%S")
            }]
            status_note = f"🔜 다음 동적 예약가: `{next_target:.4f} USDT` (+{interval_pct}% 재조정 / 남은 {rem_count}회)"
    else:
        status_note = "🏁 계획된 공백 예약 횟수 모두 소진 완료"
        session_ended = True
        end_reason = status_note
        next_orders = []

    state["orders"] = next_orders
    state["remaining_count"] = rem_count
    공백복원_상태저장(Ticker, state)
    return status_note, session_ended, end_reason


def 공백복원_예약매수_감시(Ticker: str, 현재가: float) -> bool:
    """
    메인 폴링마다 호출되어 공백 예약 매수 목표가 도달을 감시하고,
    도달 시 시장가 매수를 실행한 뒤:
    1) 바닥 Rebase 차수 기준 역순(-1씩) 차수 부여 및 엑셀 기록 (기존 차수 불변 보존)
    2) 가용 잔고 부족(InsufficientFunds) 시 더미 매수로 전환해 가상 사이클 추적 (엑셀 무오염)
    3) 실제(또는 가상) 체결가 + interval_pct%로 다음 목표가를 실시간 동적 재조정 (Dynamic Retargeting)
    4) 다음 목표가가 P_prev와 interval_pct% 이내로 근접하거나 현재가가 P_prev 이상 상향 돌파 시,
       잔여 예약 자동 취소 후 미매도 차수 점검(결번 압축 재정렬 및 거래소 대조) 자동 실행
    """
    if not GAP_RECONSTRUCTION_ENABLE or 현재가 <= 0:
        return False

    state = 공백복원_상태로드(Ticker)
    orders = state.get("orders", [])
    if not orders:
        return False

    P_prev = float(state.get("prev_price", 0.0))
    grid_cfg = trade_config[Ticker]["grid_config"]
    interval_pct = abs(float(grid_cfg.get(2, {}).get("매수간격", 0.7)))

    # [보완 1] 현재가가 쿨링 전 최하위 기준가(P_prev) 이상으로 상승 돌파 시 잔여 예약 전량 만료 폐기 및 미매도 점검
    if P_prev > 0 and 현재가 >= P_prev:
        cleared_count = len(orders)
        state["orders"] = []
        state["remaining_count"] = 0
        공백복원_상태저장(Ticker, state)
        사유 = f"현재가(`{현재가:.4f} USDT`)가 기준가(`{P_prev:.4f} USDT`) 상향 돌파 ➔ 잔여 예약 {cleared_count}개 자동 취소"
        print(f"🌪️ [공백 복원 예약 만료] {Ticker} {사유}", flush=True)
        공백복원_종료_미매도차수_점검(Ticker, 사유=사유, 현재가=현재가)
        return False

    target_order = orders[0]
    target_price = float(target_order.get("target_price", 0.0))
    if 현재가 < target_price:
        return False

    default_amt = float(grid_cfg.get(1, {}).get("매수금액", 100.0))
    amount_usdt = float(target_order.get("amount_usdt", default_amt))
    수량 = USDT금액을_수량으로변환(Ticker, amount_usdt, 현재가)
    if 수량 <= 0.0:
        return False

    insufficient_err: Optional[Exception] = None
    reserve_info: Optional[Dict[str, Any]] = None
    실제체결가 = float(현재가)
    실제수량 = 수량
    실제금액 = 수량 * float(현재가)
    매수슬리피지 = 0.0

    if EXTERNAL_RESERVE_ENABLE:
        check_res = 매수가능_유보금_사전점검(Ticker, 현재가, amount_usdt)
        if check_res["status"] == "SKIP_RETRY":
            return False
        if check_res["status"] == "BLOCK_DUMMY":
            reserve_info = check_res
            insufficient_err = RuntimeError(check_res["reason"])

    if reserve_info is None:
        try:
            order_res = bitgetX.create_market_buy_order(
                symbol=Ticker, amount=수량, params={"reduceOnly": False}
            )
            실제체결가, 실제수량, 실제금액 = 체결가_조회(
                Ticker, order_res, fallback_price=현재가, fallback_qty=수량
            )
            if 실제수량 <= 0:
                print(f"⚠️ [공백 복원 예약 매수 미체결] {Ticker} → 원장 기록 없이 다음 폴링 재시도", flush=True)
                return False
            매수슬리피지 = 슬리피지_계산(현재가, 실제체결가)
        except ccxt.InsufficientFunds as e:
            insufficient_err = e
        except ccxt.ExchangeError as e:
            err_msg = str(e).lower()
            if any(k in err_msg for k in ["insufficient", "margin", "balance"]):
                insufficient_err = e
            else:
                print(f"⚠️ [공백 복원 예약 매수 주문 실행 실패] {e}", flush=True)
                return False
        except Exception as e:
            print(f"⚠️ [공백 복원 예약 매수 주문 실행 실패] {e}", flush=True)
            return False

    rebase_level = int(state.get("base_level", 25))
    current_step = int(target_order.get("step", 1))
    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)

    # ── 잔고 부족/유보금 보호 시: 엑셀 원장에 수량=0 더미 매수로 기록 + 다음 예약가 동적 전진 ──
    if insufficient_err is not None:
        if GAP_CUT_MODE in ("NO_CUT_WITH_DUMMY", "NEVER") or reserve_info is not None:
            assigned_level = _공백복원_차수배정(Ticker, df, state, target_order)
            가상체결가 = float(현재가)
            df, is_new_dummy = _더미매수_원장추가(
                df, file_name, Ticker, assigned_level, 가상체결가, buy_type="공백복원예약"
            )
            status_note, session_ended, end_reason = _공백복원_다음예약_전진(
                Ticker, state, 가상체결가, current_step, rebase_level, amount_usdt, P_prev, interval_pct
            )
            총시도수 = 최근매수횟수(df, BUY_COOLDOWN_WINDOW_SEC)
            cfg = grid_cfg.get(assigned_level, grid_cfg.get(1, {}))
            if is_new_dummy:
                더미매수_텔레그램알림(
                    Ticker, assigned_level, 가상체결가, cfg, 총시도수,
                    buy_type="공백복원예약", status_note=status_note, reserve_info=reserve_info
                )
                봇_상태_동기화(Ticker, 현재가=가상체결가)
            print(
                f"⚠️ [공백 복원 예약 더미 전환] {Ticker} | 차수={assigned_level}차 | "
                f"가상진입가={가상체결가:.4f} USDT | {status_note} | {insufficient_err}",
                flush=True
            )
            if session_ended:
                공백복원_종료_미매도차수_점검(Ticker, 사유=end_reason, 현재가=가상체결가)
            return True

        print(f"⚠️ [공백 복원 예약 매수 잔고 부족 스킵] {insufficient_err}", flush=True)
        return False

    # 1) 실체결 성공: 역순 차수 배정 및 엑셀 원장 기록
    assigned_level = _공백복원_차수배정(Ticker, df, state, target_order)
    temp_row = pd.DataFrame([{
        "종목": Ticker,
        "차수": assigned_level,
        "매수날짜": 지금(),
        "매수가": 실제체결가,
        "매수수량": 실제수량,
        "매수금액": 실제금액,
        "매수시현재가": 현재가,
        "매수슬리피지%": round(매수슬리피지, 4),
        "최고수익률": 0.0,
        "매수유형": "공백복원예약",
    }])
    # 기존 행들의 차수는 절대로 덮어쓰지 않고 새 행만 추가!
    df = pd.concat([df, temp_row], ignore_index=True)
    매매기록저장(df, file_name)

    # 구글 시트 전송: 공백 예약 매수 체결
    _그리드_체결_일괄전송([_그리드_체결레코드(
        "BUY", Ticker, assigned_level, 실제체결가, 실제수량,
        pnl=0.0, note=f"공백 예약 매수 체결 (슬리피지 {매수슬리피지:+.4f}%)", event="GAP_RESERVE_BUY"
    )])

    # 2) ── [동적 재조정: Dynamic Retargeting] 실제 체결가 기준으로 다음 목표가 재산출 ──
    status_note, session_ended, end_reason = _공백복원_다음예약_전진(
        Ticker, state, 실제체결가, current_step, rebase_level, amount_usdt, P_prev, interval_pct
    )

    print(
        f"🎯 [공백 복원 예약 매수 체결] {Ticker} | 차수={assigned_level}차 | 체결가={실제체결가:.4f} USDT "
        f"| 슬리피지={매수슬리피지:+.4f}% | {status_note}",
        flush=True
    )

    # 3) 단일 통합 텔레그램 매수 알림 발송 (일반 그리드 매수 표준 템플릿 활용)
    try:
        title_symbol = Ticker.split('/')[0]
        손익블록 = ""
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                손익블록 = 총수익_텔레그램라인(Ticker, 현재가)
            except Exception as e:
                print(f"[예약 매수 텔레그램 - 총수익 추가 실패] {e}")
        보유금라인 = 보유금_텔레그램라인(Ticker, df)
        당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)

        cfg = grid_cfg.get(assigned_level, grid_cfg.get(1, {}))
        sell_interval = (
            float(TRAIL_STAGE1_PCT)
            if TRAILING_ENABLE
            else float(cfg.get("매도간격", TRAIL_STAGE1_PCT))
        )
        목표매도가 = 실제체결가 * (1.0 + sell_interval / 100.0)

        msg = (
            f"🚨*[{title_symbol}_그리드롱 진입 완료 (공백 복원 예약)]*🚨\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"🔢 *차수*: `{assigned_level}차` (바닥 역순: {rebase_level}차 ➔ {assigned_level}차)\n"
            f"💵 *시장가*: `{현재가:.6f} USDT`\n"
            f"🎯 *실제 체결가*: `{실제체결가:.6f} USDT`\n"
            f"📐 *슬리피지*: `{매수슬리피지:+.4f}%`\n"
            f"📦 *체결수량*: `{실제수량}`\n"
            f"💰 *체결금액*: `{실제금액:.6f} USDT`\n"
            f"🎯 *목표 매도가*: `{목표매도가:.6f} USDT` (+{sell_interval:.2f}%)\n"
            f"🌪️ *공백 복원 현황*: {status_note}\n"
            f"{손익블록}"
            f"{보유금라인}"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일손익라인}"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
    except Exception as e:
        print(f"⚠️ [공백 복원 예약 매수 텔레그램 발송 실패] {e}", flush=True)

    # 4) 공백 복원 종료 시점 미매도 차수 점검 로직 실행
    if session_ended:
        공백복원_종료_미매도차수_점검(Ticker, 사유=end_reason, 현재가=실제체결가)

    return True


def 시작시_매수기준_요약(Ticker: str, 현재가: float = 0.0) -> str:
    """
    봇 시작 알림용: 다음 매도 목표가 / 현재가 / 다음 매수 기준가 / 매수 목표가 요약.
    - 가격 내림차순(높은 가격 ➔ 낮은 가격)으로 정렬하여 표시
    - 미청산 포지션이 있을 경우 가격 상승 시 최우선 도달하는 '다음 매도 목표가' 포함
    - rebase 중: A 및 (>A 즉시 / ≤A 저점 반등) 안내
    """
    sym = Ticker.split("/")[0]

    if 현재가 <= 0:
        현재가 = 현재가조회(Ticker)

    cur_item = {
        "price": 현재가 if 현재가 > 0 else None,
        "text": f"💰 *{sym} 시작 시 현재가*: `{현재가:.6f} USDT`" if 현재가 > 0 else f"💰 *{sym} 시작 시 현재가*: `조회 실패`",
        "order": 3
    }

    try:
        df = 매매기록불러오기(trade_config[Ticker]["file_name"])
    except Exception as e:
        base_item = {
            "price": None,
            "text": f"📌 *{sym} 시작 시 기준가*: `엑셀 로드 실패 ({e})`",
            "order": 2
        }
        items = [cur_item, base_item]
        items.sort(key=lambda x: (0 if x["price"] is not None and x["price"] > 0 else 1, -(x["price"] or 0), x["order"]))
        return "\n".join(x["text"] for x in items) + "\n"

    미청산 = df[df["매도날짜"].isnull()] if (df is not None and not df.empty) else pd.DataFrame()
    grid = trade_config[Ticker].get("grid_config", GRID_TEMPLATE)
    rebase_A = 쿨링_rebase_앵커조회(Ticker)

    # 1) 다음 매도 목표가 계산 (실매수 우선, 없으면 더미 후보 표시)
    sell_item = None
    if not 미청산.empty:
        실매수_미청산_init = 미청산[실매수_마스크(미청산)]
        매도후보_원본 = 실매수_미청산_init if not 실매수_미청산_init.empty else 미청산
        매도_후보 = []
        for _, row in 매도후보_원본.iterrows():
            try:
                c_차수 = int(row["차수"])
                c_매수가 = float(row["매수가"])
                c_간격 = (
                    float(TRAIL_STAGE1_PCT)
                    if TRAILING_ENABLE
                    else (float(grid[c_차수]["매도간격"]) if c_차수 in grid else float(TRAIL_STAGE1_PCT))
                )
                c_목표가 = c_매수가 * (1 + c_간격 / 100.0)
                매도_후보.append({
                    "차수": c_차수,
                    "매수가": c_매수가,
                    "간격": c_간격,
                    "목표가": c_목표가,
                    "is_dummy": 더미행_여부(row),
                })
            except Exception:
                continue

        if 매도_후보:
            다음_매도 = min(매도_후보, key=lambda x: x["목표가"])
            dummy_tag = " [더미]" if 다음_매도.get("is_dummy") else ""
            sell_item = {
                "price": 다음_매도["목표가"],
                "text": f"📈 *{sym} 다음 매도 목표가*: `{다음_매도['목표가']:.6f} USDT` ({다음_매도['차수']}차{dummy_tag}, {다음_매도['간격']:+.2f}%)",
                "order": 1
            }

    # 2) 다음 매수 차수 판별 (단일 원장 df 기준: 실매수·더미 모두 점유 차수로 인식)
    다음차수: Optional[int] = None
    has_gap_orders_init, next_gap_lvl_init, next_gap_px_init, pending_gap_lvls_init = 공백복원_예약차수_조회(Ticker)

    for 차수 in sorted(grid.keys()):
        해당_미청산 = 미청산[미청산["차수"] == 차수] if not 미청산.empty else pd.DataFrame()
        if not 해당_미청산.empty:
            continue
        if 차수 == 1:
            다음차수 = 1
            break
        # 공백 복원 예약 대기 중이면 대기 중인 예약 차수는 건너뜀
        if has_gap_orders_init and (
            차수 in pending_gap_lvls_init
            or (next_gap_lvl_init > 0 and 차수 <= next_gap_lvl_init)
        ):
            continue
        prev_open = 미청산[미청산["차수"] == 차수 - 1] if not 미청산.empty else pd.DataFrame()
        if prev_open.empty:
            if not (has_gap_orders_init and (차수 - 1) == next_gap_lvl_init and next_gap_px_init > 0):
                break
        다음차수 = 차수
        break

    base_item = None
    buy_item = None

    if 다음차수 is None:
        if 미청산.empty:
            base_item = {
                "price": None,
                "text": f"📌 *{sym} 시작 시 기준가*: `1차 대기 (기준가 없음)`",
                "order": 2
            }
        else:
            max_open = int(미청산["차수"].max())
            base_item = {
                "price": None,
                "text": f"📌 *{sym} 시작 시 기준가*: `다음 매수 없음 (미청산 최대 {max_open}차)`",
                "order": 2
            }
    elif 다음차수 == 1:
        base_item = {
            "price": None,
            "text": f"📌 *{sym} 시작 시 기준가*: `1차 대기 (기준가 없음)`",
            "order": 2
        }
        if 즉시매수허용:
            buy_item = {
                "price": None,
                "text": f"📉 *{sym} 다음 매수*: `1차 즉시매수 가능`",
                "order": 4
            }
        else:
            buy_item = {
                "price": None,
                "text": f"📉 *{sym} 다음 매수*: `1차 RSI≤{RSI_THRESHOLD}`",
                "order": 4
            }
    else:
        간격 = float(grid[다음차수]["매수간격"])
        bounce = abs(간격)

        if rebase_A is not None:
            low = 쿨링_rebase_저점조회(Ticker)
            base_item = {
                "price": float(rebase_A),
                "text": f"📌 *{sym} 시작 시 기준가 A*: `{rebase_A:.6f} USDT` (쿨링 해제가)",
                "order": 2
            }
            if 현재가 > rebase_A:
                buy_item = {
                    "price": None,
                    "text": f"📉 *{sym} 다음 매수*: `{다음차수}차 즉시매수 가능` (현재가 > A)",
                    "order": 4
                }
            else:
                반등목표가 = float(low) * (1 + bounce / 100.0)
                buy_item = {
                    "price": 반등목표가,
                    "text": (
                        f"📉 *{sym} 저점*: `{float(low):.6f}` → "
                        f"반등 목표가 `{반등목표가:.6f}` ({다음차수}차, +{bounce:.2f}%)"
                    ),
                    "order": 4
                }
        else:
            prev_open = 미청산[미청산["차수"] == 다음차수 - 1] if not 미청산.empty else pd.DataFrame()
            if not prev_open.empty:
                prev_row = prev_open.iloc[-1]
                기준가 = float(prev_row["매수가"])
                출처 = f"{다음차수 - 1}차 더미매수가" if 더미행_여부(prev_row) else f"{다음차수 - 1}차 매수가"
            elif has_gap_orders_init and (다음차수 - 1) == next_gap_lvl_init and next_gap_px_init > 0:
                기준가 = float(next_gap_px_init)
                출처 = f"{다음차수 - 1}차 공백예약가"
            else:
                기준가 = 0.0
                출처 = f"{다음차수 - 1}차 기준가"
            목표가 = 기준가 * (1 + 간격 / 100.0)
            base_item = {
                "price": 기준가,
                "text": f"📌 *{sym} 시작 시 기준가*: `{기준가:.6f} USDT` ({출처})",
                "order": 2
            }
            buy_item = {
                "price": 목표가,
                "text": f"📉 *{sym} 다음 매수 목표가*: `{목표가:.6f} USDT` ({다음차수}차, {간격:+.2f}%)",
                "order": 4
            }

    # 3) 내림차순(높은 가격 ➔ 낮은 가격) 정렬
    items = [item for item in [sell_item, cur_item, base_item, buy_item] if item is not None]
    items.sort(key=lambda x: (
        0 if x["price"] is not None and x["price"] > 0 else 1,
        -(x["price"] or 0.0),
        x.get("order", 99)
    ))

    return "\n".join(x["text"] for x in items) + "\n"

def 최근매수횟수(df: pd.DataFrame, window_sec: int) -> int:
    """
    엑셀 기준 최근 window_sec 초 이내 '고유 차수' 개수.
    동일 차수 반복 매수(매도 후 재진입 등)는 1회로만 집계 → 급락 연타만 쿨링 대상으로.
    상승 중 체결되는 '공백복원예약' 매수는 쿨링 집계에서 제외.
    """
    if df is None or df.empty or "매수날짜" not in df.columns:
        return 0
    if "차수" not in df.columns:
        return 0
    cutoff = 지금() - timedelta(seconds=window_sec)
    dates = pd.to_datetime(df["매수날짜"], errors="coerce")
    mask = dates >= cutoff
    if "매수유형" in df.columns:
        btype_s = df["매수유형"].where(df["매수유형"].notna(), "").astype(str).str.strip()
        mask = mask & (~btype_s.isin(["공백복원예약", "더미_공백복원예약"]))
    recent = df.loc[mask]
    if recent.empty:
        return 0
    return int(recent["차수"].nunique())


# ===============================
# 공통 유틸
# ===============================
def 현재가조회(Ticker: str) -> float:
    """현재가 조회 (실패 시 0.0 반환)"""
    try:
        ticker = bitgetX.fetch_ticker(Ticker)
        px = float(ticker["last"])
        if px > 0:
            _최근_현재가_캐시[Ticker] = px
        return px
    except Exception as e:
        print(f"[현재가 조회 실패] {Ticker} / {e}")
        return 0.0

def USDT금액을_수량으로변환(Ticker: str, 금액: float, 현재가: float = 0.0) -> float:
    """
    USDT 금액을 거래소 수량 단위로 변환
    - 현재가 인자를 받으면 fetch_ticker 중복 호출 방지 (성능 최적화)
    - 최소 주문 수량 미만이면 0.0 반환
    """
    try:
        가격 = 현재가 if 현재가 > 0 else 현재가조회(Ticker)
        if 가격 <= 0:
            raise ValueError("가격이 0이거나 음수입니다.")
        market = bitgetX.market(Ticker) if Ticker in bitgetX.markets else bitgetX.load_markets().get(Ticker, {})
        precision_raw = market.get('precision', {}).get('amount') if market else None
        precision = 4 if (precision_raw is None or precision_raw < 1) else int(precision_raw)
        min_qty = market.get('limits', {}).get('amount', {}).get('min', 0.0001) if market else 0.0001
        수량 = round(금액 / 가격, precision)
        if 수량 < min_qty:
            print(f"❌ 주문 실패: 계산된 수량 {수량} < 최소 수량 {min_qty}")
            return 0.0
        return float(수량)
    except Exception as e:
        print(f"[수량 변환 에러] {e}")
        return 0.0


def _거래소_수량_내림(Ticker: str, qty: float) -> Tuple[float, float]:
    """
    주문 수량을 거래소 amount precision 단위로 무조건 내림(ROUND_DOWN) 변환.
    D 전략 부분 상계 시 반올림으로 인해 예상 손실이 적립금을 초과하는 현상을 차단합니다.
    [반환] (내림된 수량, 최소 주문 수량 min_qty)
    """
    try:
        q_val = float(qty or 0.0)
        if q_val <= 0:
            return 0.0, 0.0001
        market = bitgetX.market(Ticker) if Ticker in bitgetX.markets else bitgetX.load_markets().get(Ticker, {})
        precision_raw = market.get('precision', {}).get('amount') if market else None
        min_qty = float(market.get('limits', {}).get('amount', {}).get('min', 0.0001) or 0.0001) if market else 0.0001

        d_qty = Decimal(str(q_val))
        if precision_raw is None:
            step = Decimal("0.0001")
        else:
            p_num = float(precision_raw)
            if 0 < p_num < 1:
                step = Decimal(str(precision_raw))
            elif p_num >= 1:
                step = Decimal("1").scaleb(-int(p_num))
            else:
                step = Decimal("0.0001")

        floored = (d_qty / step).to_integral_value(rounding=ROUND_DOWN) * step
        return round(max(0.0, float(floored)), 8), min_qty
    except Exception as e:
        print(f"[거래소 수량 내림 변환 오류] {e}", flush=True)
        return 0.0, 0.0001


# --- 실제 체결가 조회 함수 ---
def 체결가_조회(Ticker: str,
              order_result: Optional[dict],
              fallback_price: float,
              fallback_qty: float) -> Tuple[float, float, float]:
    """
    주문의 '실제 평균 체결가 / 실제 체결수량'을 조회합니다.

    [동작 순서]
    1. create_*_order 반환값(order_result)에 전량 체결 정보가 있으면 즉시 사용
    2. order_id로 fetch_order를 FILL_FETCH_RETRIES만큼 재시도
       - 최종 상태(closed/canceled/expired/rejected)면 체결된 만큼만 반환
       - 체결 0개로 끝난 주문(취소/거부)은 (fallback_price, 0.0, 0.0) 반환 → 미체결
    3. fetch_order로 확인 불가 시 fetch_my_trades에서 같은 주문 ID 체결을 합산
    4. 그래도 확인 불가하면 '미체결'로 간주 (2026-12-30 사고: 미체결 주문을 시세로 대신 기록하던 fallback 제거)

    [반환값]
    (실제체결가, 실제체결수량, 실제체결금액)
    - 실제체결수량 <= 0 이면 호출부는 반드시 원장 기록 없이 건너뛰어야 합니다.
    - 실제체결수량 < 주문수량 이면 부분 체결입니다.
    """
    req_qty = float(fallback_qty or 0.0)
    final_states = ("closed", "canceled", "cancelled", "expired", "rejected")

    def _추출(o: Optional[dict]) -> Tuple[float, float, float, str]:
        if not o:
            return 0.0, 0.0, 0.0, ""
        avg = float(o.get('average') or 0.0)
        filled = float(o.get('filled') or 0.0)
        cost = float(o.get('cost') or 0.0)
        status = str(o.get('status') or "").lower()
        if avg <= 0 and filled > 0 and cost > 0:
            avg = cost / filled
        if cost <= 0 and avg > 0 and filled > 0:
            cost = avg * filled
        return avg, filled, cost, status

    # 1단계: 즉시 응답에서 전량 체결 확인
    if order_result:
        try:
            avg_f, filled_f, cost_f, status = _추출(order_result)
            if avg_f > 0 and filled_f > 0 and (status == "closed" or filled_f >= req_qty * 0.999):
                return avg_f, filled_f, cost_f
        except Exception as e:
            print(f"[체결가 즉시 추출 실패] {e}")

    # 2단계: order_id로 재조회
    order_id = None
    try:
        if order_result:
            order_id = order_result.get('id')
    except Exception:
        pass

    last_partial: Optional[Tuple[float, float, float]] = None
    if order_id:
        for attempt in range(1, FILL_FETCH_RETRIES + 1):
            try:
                time.sleep(FILL_FETCH_DELAY)
                fetched = bitgetX.fetch_order(order_id, Ticker)
                avg_f, filled_f, cost_f, status = _추출(fetched)
                if status in final_states:
                    if avg_f > 0 and filled_f > 0:
                        if filled_f < req_qty * 0.999:
                            print(
                                f"⚠️ [부분 체결] {Ticker} 주문 {order_id} | 주문 {req_qty} / 체결 {filled_f} "
                                f"(상태={status}, 평균가={avg_f})",
                                flush=True
                            )
                        return avg_f, filled_f, cost_f
                    print(
                        f"⚠️ [미체결] {Ticker} 주문 {order_id} | 주문 {req_qty} / 체결 0 (상태={status}) → 원장 기록 안 함",
                        flush=True
                    )
                    return float(fallback_price), 0.0, 0.0
                if avg_f > 0 and filled_f > 0:
                    last_partial = (avg_f, filled_f, cost_f)
            except Exception as e:
                if attempt == FILL_FETCH_RETRIES:
                    print(f"[fetch_order 최종 실패 {attempt}/{FILL_FETCH_RETRIES}] {e}")

        # 3단계: 체결 내역(my_trades)에서 같은 주문 ID 합산
        try:
            since_ms = int((time.time() - 600) * 1000)
            trades = bitgetX.fetch_my_trades(Ticker, since=since_ms, limit=100)
            same = [t for t in (trades or []) if str(t.get('order')) == str(order_id)]
            if same:
                q = sum(float(t.get('amount') or 0.0) for t in same)
                c = sum(float(t.get('cost') or (float(t.get('price') or 0.0) * float(t.get('amount') or 0.0))) for t in same)
                if q > 0 and c > 0:
                    return c / q, q, c
        except Exception as e:
            print(f"[체결내역 조회 실패] {e}")

        if last_partial is not None:
            print(f"⚠️ [부분 체결 추정] {Ticker} 주문 {order_id} | 체결 {last_partial[1]} / 주문 {req_qty}", flush=True)
            return last_partial

    # 4단계: 확인 불가 → 미체결 간주 (시세로 대신 기록하지 않음)
    msg = (
        f"⚠️ [체결 확인 불가 → 미체결 간주] {Ticker} 주문 {order_id} | 주문수량 {req_qty} | "
        f"참고 시세 {fallback_price} — 거래소 포지션과 원장 수량을 확인하세요."
    )
    print(msg, flush=True)
    try:
        telegram_alert.SendMessage(msg)
    except Exception:
        pass
    return float(fallback_price), 0.0, 0.0


def 슬리피지_계산(시장가: float, 체결가: float) -> float:
    """
    슬리피지(%) 계산 = (체결가 - 시장가) / 시장가 × 100
    - 매수: 양수 = 시장가보다 비싸게 체결 (불리), 음수 = 싸게 체결 (유리)
    - 매도: 양수 = 시장가보다 비싸게 체결 (유리), 음수 = 싸게 체결 (불리)
    """
    if 시장가 <= 0:
        return 0.0
    return (체결가 - 시장가) / 시장가 * 100.0


_매도_원장컬럼 = (
    "매도날짜", "매도가", "매도수량", "매도금액", "매도시현재가", "매도슬리피지%",
    "수수료", "실현손익", "수익률", "누적실현손익", "청산유형",
)


def _부분체결_원장분할(df: pd.DataFrame, idx: Any, 체결수량: float) -> Tuple[pd.DataFrame, float]:
    """
    매도 주문이 부분 체결된 경우 원장 행을 분할합니다.
    - 원래 행(idx): 매수수량/매수금액을 체결 수량 비율만큼으로 줄임 (이후 호출부가 청산 기록)
    - 잔여 수량: 같은 차수·매수가·매수날짜·매수유형·최고수익률을 이어받은 미청산 행으로 새로 추가
    [반환] (df, 체결분_매수금액)  — 전량 체결이면 df 그대로, 원래 매수금액 반환
    """
    orig_qty = float(df.at[idx, "매수수량"])
    orig_cost = float(df.at[idx, "매수금액"])
    fill = float(체결수량 or 0.0)
    rem_qty = round(orig_qty - fill, 8)
    if fill <= 0 or orig_qty <= 0 or rem_qty <= max(1e-8, orig_qty * 0.001):
        return df, orig_cost

    ratio = fill / orig_qty
    fill_cost = orig_cost * ratio
    rem_row = df.loc[idx].copy()
    for col in _매도_원장컬럼:
        if col in rem_row.index:
            rem_row[col] = pd.NaT if col == "매도날짜" else (None if col == "청산유형" else float("nan"))
    rem_row["매수수량"] = rem_qty
    rem_row["매수금액"] = orig_cost - fill_cost

    df.at[idx, "매수수량"] = fill
    df.at[idx, "매수금액"] = fill_cost

    new_idx = (int(df.index.max()) + 1) if len(df.index) else 0
    df = pd.concat([df, pd.DataFrame([rem_row.to_dict()], index=[new_idx])])
    print(
        f"✂️ [부분 체결 원장 분할] 차수 {int(df.at[idx, '차수'])} | 체결 {fill} 청산 / 잔여 {rem_qty} 미청산 유지",
        flush=True
    )
    return df, fill_cost


# --- 미실현 손익 / 누적실현손익 / 총 수익 체크 함수 ---
def 미실현손익조회_거래소(Ticker: str) -> Optional[float]:
    """
    거래소 fetch_positions로 현재 포지션의 미실현 손익(USDT)을 조회.
    [반환] float : 정상 조회 (포지션 없으면 0.0)
            None  : API 실패 (호출 측에서 fallback 처리)
    """
    try:
        positions = bitgetX.fetch_positions([Ticker])
        unrealized = 0.0
        for pos in positions:
            if pos.get('symbol') != Ticker:
                continue
            contracts = float(pos.get('contracts', 0) or 0)
            if contracts == 0:
                continue  # 포지션 없음
            upnl = pos.get('unrealizedPnl', 0)
            if upnl is None:
                # ccxt 표준 필드 없으면 raw info에서 시도
                upnl = pos.get('info', {}).get('unrealisedPnl', 0) or 0
            unrealized += float(upnl)
        return unrealized
    except Exception as e:
        print(f"[미실현 손익 조회 실패 - 거래소] {e}")
        return None


def 미실현손익조회_엑셀(Ticker: str, 현재가: float) -> float:
    """
    엑셀 매수가/수량 + 현재가로 미실현 손익(USDT)을 자체 계산.
    수수료는 매도 예상가 × 수수료율로 추정 반영.
    """
    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)
    미청산 = df[df["매도날짜"].isnull() & 실매수_마스크(df)]
    if 미청산.empty:
        return 0.0

    수수료율 = float(trade_config[Ticker]["수수료율"])
    unrealized = 0.0
    for _, row in 미청산.iterrows():
        매수수량 = float(row["매수수량"])
        매수금액 = float(row["매수금액"])
        예상매도금액 = 현재가 * 매수수량
        예상수수료 = 예상매도금액 * 수수료율
        unrealized += (예상매도금액 - 매수금액 - 예상수수료)
    return unrealized


def 누적실현손익_조회(Ticker: str) -> float:
    """
    엑셀에서 가장 최근의 누적실현손익 값 조회.
    max() 대신 시간순 마지막 행의 누적값 사용 (음수 누적 시 정확).
    """
    file_name = trade_config[Ticker]["file_name"]
    try:
        df = 매매기록불러오기(file_name)
        return 직전누적실현손익(df)  # 헬퍼 함수 사용
    except Exception as e:
        print(f"[누적실현손익 조회 실패] {e}")
        return 0.0


def 총수익_계산(Ticker: str, 현재가: float) -> Tuple[float, float, float, float, float]:
    """
    총 수익 계산
    [반환] (미실현, 누적실현, 총합, baseline, 사이클수익)
    사이클수익 = 총합 - baseline  (목표 판정·텔레그램 표시에 사용)
    """
    if PROFIT_SOURCE == "EXCHANGE":
        미실현 = 미실현손익조회_거래소(Ticker)
        if 미실현 is None:  # 거래소 API 실패 → EXCEL fallback
            미실현 = 미실현손익조회_엑셀(Ticker, 현재가)
    else:
        미실현 = 미실현손익조회_엑셀(Ticker, 현재가)

    누적실현 = 누적실현손익_조회(Ticker)
    총합 = 미실현 + 누적실현
    baseline = 총수익_baseline_조회(Ticker)
    사이클수익 = 총합 - baseline
    return 미실현, 누적실현, 총합, baseline, 사이클수익


def 총수익_텔레그램라인(Ticker: str, 현재가: float) -> str:
    """매도/시작 등 텔레그램에 붙이는 총수익 요약 블록 (사이클 핵심 정보만 표시)"""
    미실현, 누적실현, 총합, baseline, 사이클 = 총수익_계산(Ticker, 현재가)
    회차 = 총수익_사이클회차_조회(Ticker)
    return (
        f"🔁 *사이클*: `{회차}회차`\n"
        f"💰 *미실현*: `{미실현:+.4f} USDT`\n"
        f"🎯 *사이클 수익*: `{사이클:+.4f} USDT` "
        f"(목표 {TOTAL_PROFIT_TARGET_USDT} USDT)\n"
    )


def 당일실현손익_조회(
    Ticker: str,
    df: Optional[pd.DataFrame] = None,
    now_kst: Optional[datetime] = None,
) -> Dict[str, Any]:
    """KST 09:00 기준 당일(영업일) 실현손익 및 매도 건수 집계 (일일정산/대시보드와 동일 기준)."""
    if df is None:
        file_name = trade_config[Ticker]["file_name"]
        df = 매매기록불러오기(file_name)

    settlement_hour = int(globals().get("SETTLEMENT_HOUR_KST", 9))
    now_dt = now_kst if now_kst is not None else 지금()
    if getattr(now_dt, "tzinfo", None) is not None:
        now_dt = now_dt.astimezone(KST).replace(tzinfo=None)

    today_start = now_dt.replace(hour=settlement_hour, minute=0, second=0, microsecond=0)
    if now_dt < today_start:
        today_start -= timedelta(days=1)
    today_end = today_start + timedelta(days=1)
    return _정산_데이터_집계(df, today_start, today_end)


def 당일실현손익_텔레그램라인(
    Ticker: str,
    df: Optional[pd.DataFrame] = None,
    now_kst: Optional[datetime] = None,
) -> str:
    """매수·매도 텔레그램 알림에 붙이는 당일(KST 09:00~) 실현손익 요약 라인 생성."""
    try:
        st = 당일실현손익_조회(Ticker, df=df, now_kst=now_kst)
        settlement_hour = int(globals().get("SETTLEMENT_HOUR_KST", 9))

        def _norm(val: Any) -> float:
            v = float(val or 0.0)
            return 0.0 if abs(v) < 5e-5 else v

        net_pnl = _norm(st.get("실현수익", 0.0))
        sell_cnt = int(st.get("매도건수", 0) or 0)
        grid_cnt = int(st.get("그리드건수", 0) or 0)
        grid_pnl = _norm(st.get("그리드수익", 0.0))
        offset_cnt = int(st.get("구제상계건수", 0) or 0)
        offset_loss = _norm(st.get("구제상계손실", 0.0))
        gap_cnt = int(st.get("공백손절건수", 0) or 0)
        gap_loss = _norm(st.get("공백실현손실", 0.0))

        extra_parts: List[str] = []
        has_offset = offset_cnt > 0 or abs(offset_loss) >= 5e-5
        has_gap = gap_cnt > 0 or abs(gap_loss) >= 5e-5
        if has_offset or has_gap:
            if grid_cnt > 0:
                avg_grid_pnl = _norm(grid_pnl / grid_cnt)
                extra_parts.append(
                    f"익절 `{grid_pnl:+.4f}`({grid_cnt}건·건당 `{avg_grid_pnl:+.4f}`)"
                )
            else:
                extra_parts.append(f"익절 `{grid_pnl:+.4f}`")
            if has_offset:
                extra_parts.append(f"구제 `{offset_loss:+.4f}`")
            if has_gap:
                extra_parts.append(f"손절 `{gap_loss:+.4f}`")

        if sell_cnt > 0 and not (has_offset or has_gap):
            avg_sell_pnl = _norm(net_pnl / sell_cnt)
            detail = f"매도 {sell_cnt}건 · 매도당 평균 `{avg_sell_pnl:+.4f}`"
        else:
            detail = f"매도 {sell_cnt}건"
        if extra_parts:
            detail += " | " + " / ".join(extra_parts)

        return (
            f"📅 *당일 실현손익 ({settlement_hour:02d}:00~)*: "
            f"`{net_pnl:+.4f} USDT` ({detail})\n"
        )
    except Exception as e:
        print(f"[당일 실현손익 텔레그램라인 생성 실패] {e}", flush=True)
        return ""


# --- 거래소 잔고 및 보유금 현황 함수 ---
_최근_잔여보유금_캐시: Optional[float] = None

def 거래소_USDT_잔고조회(allow_cache_fallback: bool = True) -> Optional[float]:
    """
    거래소 fetch_balance로 선물 계좌의 남아있는 가용 USDT(free) 잔고 조회.
    ccxt 표준 필드 및 비트겟 v2 raw data를 탐색하여 안전하게 float로 반환.
    allow_cache_fallback=True 시 API 일시 오류 때 직전 성공 캐시값을 fallback으로 사용.
    allow_cache_fallback=False 시 실패하면 None 반환 (사전 점검 게이트용).
    """
    global _최근_잔여보유금_캐시
    try:
        balance = bitgetX.fetch_balance(params={"type": "swap"})

        free_val = None
        # 1) 표준 ccxt 구조 탐색
        if "USDT" in balance and isinstance(balance["USDT"], dict):
            free_val = balance["USDT"].get("free")
        if free_val is None and "free" in balance and isinstance(balance["free"], dict):
            free_val = balance["free"].get("USDT")

        # 2) raw info 탐색 (fallback)
        if free_val is None:
            info = balance.get("info", {})
            data_items = []
            if isinstance(info, list):
                data_items = info
            elif isinstance(info, dict):
                data = info.get("data")
                if isinstance(data, list):
                    data_items = data
                elif isinstance(data, dict):
                    data_items = [data]

            for item in data_items:
                if not isinstance(item, dict):
                    continue
                coin = str(item.get("marginCoin") or item.get("coin") or "").upper()
                if coin == "USDT":
                    avail = (
                        item.get("available")
                        or item.get("availableBalance")
                        or item.get("crossMarginAvailable")
                        or item.get("maxTransferOut")
                    )
                    if avail is not None:
                        free_val = avail
                        break

        if free_val is not None:
            _최근_잔여보유금_캐시 = float(free_val)
            return _최근_잔여보유금_캐시

    except Exception as e:
        print(f"[거래소 가용 잔고 조회 실패] {e}")

    return _최근_잔여보유금_캐시 if allow_cache_fallback else None


# --- 외부 전략(떨사오팔) 유보금 보호 및 40일 고점 판정 헬퍼 ---
_external_reserve_excel_cache: Dict[str, Any] = {
    "path": None,
    "mtime": None,
    "invest_map": None,
}
_external_high40_cache: Dict[str, Dict[str, float]] = {}
_reserve_fail_since: Dict[str, float] = {}
_reserve_fail_last_log: Dict[str, float] = {}
_reserve_fail_alerted: Dict[str, bool] = {}


def _외부전략_40일고점_조회(symbol: str, allow_cache_fallback: bool = False) -> Optional[float]:
    """
    Bitget 일봉(1d) OHLCV에서 주말(토·일) 봉을 제외한 최근 40거래일 종가 고점 산출.
    5분 TTL 캐시로 API 호출 부하를 최소화하며, 실패 시 allow_cache_fallback에 따라 처리.
    """
    now = time.time()
    cached = _external_high40_cache.get(symbol)
    if cached and (now - cached["time"] < float(EXTERNAL_RESERVE_HIGH_DROP_CACHE_SEC)):
        return float(cached["high"])

    try:
        ohlcv = bitgetX.fetch_ohlcv(
            symbol,
            timeframe="1d",
            limit=int(EXTERNAL_RESERVE_HIGH_DROP_FETCH_LIMIT),
        )
        if not ohlcv:
            raise ValueError("1d OHLCV empty")

        weekday_closes: List[float] = []
        all_closes: List[float] = []
        for c in ohlcv:
            if not c or len(c) < 5 or c[0] is None or c[4] is None:
                continue
            try:
                ts_sec = float(c[0]) / 1000.0
                close_px = float(c[4])
            except Exception:
                continue
            if close_px <= 0:
                continue
            all_closes.append(close_px)
            if datetime.fromtimestamp(ts_sec, tz=timezone.utc).weekday() < 5:
                weekday_closes.append(close_px)

        lookback = max(1, int(EXTERNAL_RESERVE_HIGH_DROP_LOOKBACK_DAYS))
        target_closes = weekday_closes[-lookback:] if weekday_closes else all_closes[-lookback:]
        if not target_closes:
            raise ValueError("valid close prices empty")

        high_40d = float(max(target_closes))
        if high_40d <= 0:
            raise ValueError(f"invalid high_40d={high_40d}")

        _external_high40_cache[symbol] = {"time": now, "high": high_40d}
        return high_40d
    except Exception as e:
        print(f"[외부전략 40일 고점 조회 실패] {symbol} / {e}")
        if allow_cache_fallback and cached and float(cached.get("high", 0.0) or 0.0) > 0:
            return float(cached["high"])
        return None


def _외부전략_엑셀_투자금로드(allow_cache_fallback: bool = False) -> Tuple[Optional[Dict[str, float]], str]:
    """
    떨사오팔 엑셀 '투자금' 시트를 mtime 캐시와 read_only=True로 읽어 종목별 투자금 dict 반환.
    """
    path = EXTERNAL_RESERVE_EXCEL_PATH
    cached_map = _external_reserve_excel_cache.get("invest_map")
    try:
        if not path or not os.path.exists(path):
            raise FileNotFoundError(f"엑셀 파일 없음: {path}")

        mtime = os.path.getmtime(path)
        if (
            _external_reserve_excel_cache.get("path") == path
            and _external_reserve_excel_cache.get("mtime") == mtime
            and isinstance(cached_map, dict)
            and cached_map
        ):
            return dict(cached_map), ""

        target_codes = {
            str(c).strip().upper()
            for c in (EXTERNAL_RESERVE_STOCK_CODES or [])
            if str(c).strip()
        }
        if not target_codes:
            raise ValueError("EXTERNAL_RESERVE_STOCK_CODES 비어 있음")

        from openpyxl import load_workbook
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            if EXTERNAL_RESERVE_SHEET_NAME not in wb.sheetnames:
                raise ValueError(f"시트 '{EXTERNAL_RESERVE_SHEET_NAME}' 없음")
            ws = wb[EXTERNAL_RESERVE_SHEET_NAME]
            invest_map: Dict[str, float] = {}
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row) < 2:
                    continue
                raw_code = row[0]
                if raw_code is None:
                    continue
                code = str(raw_code).strip().upper()
                if code not in target_codes:
                    continue

                raw_val = row[1]
                if (raw_val is None or str(raw_val).strip() == "") and len(row) >= 6:
                    raw_val = row[5]
                try:
                    val = float(raw_val)
                except Exception:
                    continue
                if math.isfinite(val) and val > 0:
                    invest_map[code] = val
        finally:
            wb.close()

        missing_codes = sorted(target_codes - set(invest_map.keys()))
        if missing_codes:
            raise ValueError(f"대상 종목 투자금 누락/비정상: {missing_codes}")

        _external_reserve_excel_cache["path"] = path
        _external_reserve_excel_cache["mtime"] = mtime
        _external_reserve_excel_cache["invest_map"] = dict(invest_map)
        return dict(invest_map), ""
    except Exception as e:
        err_msg = str(e)
        if allow_cache_fallback and isinstance(cached_map, dict) and cached_map:
            return dict(cached_map), err_msg
        return None, err_msg


def 외부전략_유보금_조회(
    Ticker: str = "",
    현재가: float = 0.0,
    allow_cache_fallback: bool = False,
) -> Tuple[Optional[float], Dict[str, Any]]:
    """
    떨사오팔 '투자금' 시트와 40거래일 고점 대비 -40% 여부를 결합해 보호 유보금(USDT) 산출.
    - 일반 구간(< -40%): sum(투자금 × 1.0) × 1.10
    - 대폭락 구간(>= -40%): sum(투자금 × 1.5) × 1.10
    """
    if not EXTERNAL_RESERVE_ENABLE:
        return 0.0, {
            "enabled": False,
            "reserve_usdt": 0.0,
            "base_invest": 0.0,
            "applied_multiplier": 1.0,
            "is_high_drop": False,
            "high_40d": 0.0,
            "drop_pct": 0.0,
            "error": "",
        }

    invest_map, excel_err = _외부전략_엑셀_투자금로드(allow_cache_fallback=allow_cache_fallback)
    if invest_map is None:
        return None, {"enabled": True, "error": f"떨사오팔 엑셀 조회 실패: {excel_err}"}

    ticker_base = Ticker.split("/")[0].strip().upper() if Ticker else ""
    base_invest = 0.0
    weighted_invest = 0.0
    any_high_drop = False
    rep_high_40d = 0.0
    rep_drop_pct = 0.0
    details: Dict[str, Dict[str, Any]] = {}

    for sc, inv in invest_map.items():
        sym = Ticker if (ticker_base and ticker_base == sc and "/" in Ticker) else f"{sc}/USDT:USDT"
        px = 0.0
        if ticker_base == sc and float(현재가 or 0.0) > 0:
            px = float(현재가)
        elif float(_최근_현재가_캐시.get(sym, 0.0) or 0.0) > 0:
            px = float(_최근_현재가_캐시.get(sym, 0.0))
        else:
            try:
                px = float(현재가조회(sym) or 0.0)
            except Exception:
                px = 0.0

        high_40d = _외부전략_40일고점_조회(sym, allow_cache_fallback=allow_cache_fallback)
        if high_40d is None or high_40d <= 0 or px <= 0:
            if not allow_cache_fallback:
                return None, {
                    "enabled": True,
                    "error": f"40일 고점 또는 현재가 조회 실패 ({sym}: high={high_40d}, px={px})",
                }
            drop_ratio = 0.0
            is_high_drop = False
            mult = 1.0
            high_val = float(high_40d or 0.0)
        else:
            drop_ratio = max(0.0, (high_40d - px) / high_40d)
            is_high_drop = drop_ratio >= float(EXTERNAL_RESERVE_HIGH_DROP_THRESHOLD)
            mult = float(EXTERNAL_RESERVE_HIGH_DROP_MULTIPLIER) if is_high_drop else 1.0
            high_val = float(high_40d)

        base_invest += inv
        weighted_invest += inv * mult
        if is_high_drop:
            any_high_drop = True
        if rep_high_40d <= 0 or ticker_base == sc:
            rep_high_40d = high_val
            rep_drop_pct = drop_ratio * 100.0
        details[sc] = {
            "symbol": sym,
            "invest": inv,
            "price": px,
            "high_40d": high_val,
            "drop_pct": round(drop_ratio * 100.0, 2),
            "is_high_drop": is_high_drop,
            "multiplier": mult,
        }

    reserve_usdt = round(weighted_invest * float(EXTERNAL_RESERVE_BUFFER_RATIO), 4)
    applied_mult = round(weighted_invest / base_invest, 4) if base_invest > 0 else 1.0
    return reserve_usdt, {
        "enabled": True,
        "reserve_usdt": reserve_usdt,
        "base_invest": round(base_invest, 4),
        "applied_multiplier": applied_mult,
        "is_high_drop": any_high_drop,
        "high_40d": round(rep_high_40d, 6),
        "drop_pct": round(rep_drop_pct, 2),
        "details": details,
        "error": excel_err,
    }


def _유보금_실패상태_초기화(Ticker: str) -> None:
    _reserve_fail_since.pop(Ticker, None)
    _reserve_fail_last_log.pop(Ticker, None)
    _reserve_fail_alerted.pop(Ticker, None)


def _유보금_스킵_로그및경고(Ticker: str, reason: str) -> None:
    now = time.time()
    since = _reserve_fail_since.setdefault(Ticker, now)
    last_log = _reserve_fail_last_log.get(Ticker, 0.0)
    if (now - last_log) >= float(EXTERNAL_RESERVE_LOG_THROTTLE_SEC):
        _reserve_fail_last_log[Ticker] = now
        print(
            f"⚠️ [유보금 사전점검 실패 - 이번 폴링 매수 스킵] {Ticker} | 사유: {reason}",
            flush=True,
        )
    if (not _reserve_fail_alerted.get(Ticker, False)) and ((now - since) >= float(EXTERNAL_RESERVE_ALERT_AFTER_SEC)):
        _reserve_fail_alerted[Ticker] = True
        try:
            title_sym = Ticker.split("/")[0]
            telegram_alert.SendMessage(
                f"🚨 *[{title_sym}_유보금 보호 조회 연속 실패]*\n"
                f"━━━━━━━━━━━━━━━\n"
                f"📊 *종목*: `{Ticker}`\n"
                f"⏱ *지속 시간*: `{int(now - since)}초` 이상\n"
                f"⚠️ *원인*: `{reason}`\n"
                f"🛡️ *동작*: 떨사오팔 유보금 보호를 위해 복구 전까지 신규 실매수를 일시 스킵 중입니다.\n"
                f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                f"━━━━━━━━━━━━━━━"
            )
        except Exception as e:
            print(f"[유보금 실패 경고 텔레그램 발송 실패] {e}")


def 매수가능_유보금_사전점검(Ticker: str, 현재가: float, buy_cost_usdt: float) -> Dict[str, Any]:
    """
    실주문 직전 (계좌 가용 잔고 - 떨사오팔 유보금) >= 이번 차수 필요 금액 여부를 검사.
    - status: "ALLOW" | "BLOCK_DUMMY" | "SKIP_RETRY"
    """
    if not EXTERNAL_RESERVE_ENABLE:
        return {"status": "ALLOW", "enabled": False}

    reserve_usdt, meta = 외부전략_유보금_조회(
        Ticker=Ticker, 현재가=현재가, allow_cache_fallback=False
    )
    if reserve_usdt is None:
        reason = str(meta.get("error") or "떨사오팔 유보금 산출 실패")
        _유보금_스킵_로그및경고(Ticker, reason)
        return {"status": "SKIP_RETRY", "enabled": True, "reason": reason}

    free_usdt = 거래소_USDT_잔고조회(allow_cache_fallback=False)
    if free_usdt is None:
        reason = "Bitget 실시간 가용 잔고 조회 실패"
        _유보금_스킵_로그및경고(Ticker, reason)
        return {"status": "SKIP_RETRY", "enabled": True, "reason": reason}

    _유보금_실패상태_초기화(Ticker)
    effective_free = float(free_usdt) - float(reserve_usdt)
    buy_cost = float(buy_cost_usdt)
    if effective_free >= buy_cost:
        return {
            "status": "ALLOW",
            "free_usdt": float(free_usdt),
            "effective_free": effective_free,
            "buy_cost": buy_cost,
            **meta,
        }

    return {
        "status": "BLOCK_DUMMY",
        "free_usdt": float(free_usdt),
        "effective_free": effective_free,
        "buy_cost": buy_cost,
        **meta,
        "reason": (
            f"떨사오팔 유보금 보호 (계좌 {free_usdt:.2f} - 유보 {reserve_usdt:.2f} "
            f"= 실효 {effective_free:.2f} < 필요 {buy_cost:.2f} USDT)"
        ),
    }


def 보유금_현황_조회(Ticker: str, df: Optional[pd.DataFrame] = None) -> Tuple[float, Optional[float], Optional[float]]:
    """
    현재 진입한 총 금액, 남아있는 보유금(가용잔고), 총 보유금을 계산하여 반환.
    [반환] (현재진입총금액, 남아있는보유금, 총보유금)
    - 현재진입총금액: 엑셀 미청산 차수들의 매수금액 합계 (USDT)
    - 남아있는보유금: 거래소 선물 계좌의 가용 USDT 잔고 (USDT)
    - 총보유금: 현재진입총금액 + 남아있는보유금
    """
    if df is None:
        file_name = trade_config[Ticker]["file_name"]
        df = 매매기록불러오기(file_name)

    미청산 = df[df["매도날짜"].isnull() & 실매수_마스크(df)]
    if 미청산.empty:
        현재진입 = 0.0
    else:
        현재진입 = float(pd.to_numeric(미청산["매수금액"], errors="coerce").fillna(0.0).sum())

    남아있는보유금 = 거래소_USDT_잔고조회()
    if 남아있는보유금 is not None:
        총보유금 = 현재진입 + 남아있는보유금
    else:
        총보유금 = None

    return 현재진입, 남아있는보유금, 총보유금


def 보유금_텔레그램라인(Ticker: str, df: Optional[pd.DataFrame] = None) -> str:
    """
    그리드 매매 텔레그램 알림용 [현재 진입한 총 금액 + 남아있는 보유금의 금액 = 총 보유금] 문자열 라인 생성.
    """
    try:
        현재진입, 잔여, 총보유 = 보유금_현황_조회(Ticker, df)
        if 잔여 is not None and 총보유 is not None:
            return f"💼 *보유금 현황*: `[진입 {현재진입:,.4f} + 잔여 {잔여:,.4f} = 총 {총보유:,.4f} USDT]`\n"
        else:
            return f"💼 *보유금 현황*: `[진입 {현재진입:,.4f} + 잔여 조회실패 = 총 N/A USDT]`\n"
    except Exception as e:
        print(f"[보유금 텔레그램라인 생성 실패] {e}")
        return ""


def 전체_보유금_현황_조회() -> Tuple[float, Optional[float], Optional[float]]:
    """
    모든 운용 종목의 현재 진입한 총 금액 합계, 거래소 가용 잔고(잔여), 총 보유금 계산.
    [반환] (총진입금액, 남아있는보유금, 총보유금)
    """
    총진입 = 0.0
    for ticker in 종목코드목록:
        try:
            cfg = trade_config.get(ticker) or {}
            fp = cfg.get("file_name")
            if fp and os.path.exists(fp):
                df = 매매기록불러오기(fp)
                if df is not None and not df.empty:
                    미청산 = df[df["매도날짜"].isnull() & 실매수_마스크(df)]
                    if not 미청산.empty:
                        총진입 += float(pd.to_numeric(미청산["매수금액"], errors="coerce").fillna(0.0).sum())
        except Exception as e:
            print(f"[전체 보유금 현황 조회 오류 - {ticker}] {e}", flush=True)

    남아있는보유금 = 거래소_USDT_잔고조회()
    if 남아있는보유금 is not None:
        총보유금 = 총진입 + 남아있는보유금
    else:
        총보유금 = None

    return 총진입, 남아있는보유금, 총보유금



def 총수익_체크_및_청산(Ticker: str, 현재가: float) -> bool:
    """
    사이클 수익이 목표에 도달하면 전체 차수를 시장가로 청산.
    사이클 수익 = (미실현 + 누적실현) - baseline
    RESTART 시 청산 후 baseline을 새 누적실현으로 갱신.
    """
    global shutdown_requested

    # ── 1) 기능 비활성 또는 이미 청산 완료 락이 있으면 스킵 ──
    if not TOTAL_PROFIT_TARGET_ENABLE:
        return False
    if 총수익청산락_여부(Ticker):
        return False

    # ── 2) 총 수익 계산 ──
    미실현, 누적실현, 총합, baseline, 사이클수익 = 총수익_계산(Ticker, 현재가)

    # ── 3) 목표 미달 시 종료 (사이클 수익 기준) ──
    if 사이클수익 < TOTAL_PROFIT_TARGET_USDT:
        return False

    # ── 4) 목표 도달 → 전체 청산 시작 ──
    print(
        f"🎯 총 수익 목표 도달! "
        f"사이클 {사이클수익:+.4f} = (미실현 {미실현:+.4f} + 누적 {누적실현:+.4f}) "
        f"- baseline {baseline:+.4f} "
        f"(목표 {TOTAL_PROFIT_TARGET_USDT})",
        flush=True
    )

    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)
    미청산 = df[df["매도날짜"].isnull()]
    실매수_미청산 = 미청산[실매수_마스크(미청산)] if not 미청산.empty else 미청산
    더미_미청산 = 미청산[더미행_마스크(미청산)] if not 미청산.empty else 미청산

    청산_차수_수 = 0
    총_청산_손익 = 0.0
    수수료율 = float(trade_config[Ticker]["수수료율"])

    # --- 핵심: 누적값을 변수로 추적 ---
    누적_추적기 = 직전누적실현손익(df)

    if 실매수_미청산.empty and 더미_미청산.empty:
        # 미청산 포지션 없는데 수익 목표 도달 (거의 누적실현만으로) → 락만 걸고 종료
        print(f"ℹ️ 미청산 포지션 없음. 누적실현만으로 목표 도달.")
    else:
        전체청산_레코드: List[Optional[Dict[str, Any]]] = []
        청산_회차 = 총수익_사이클회차_조회(Ticker)
        if not 실매수_미청산.empty:
            _원장_컬럼타입_정규화(df)
        for idx, row in 실매수_미청산.sort_values(by=["차수"], ascending=False).iterrows():
            차수 = int(row["차수"])
            매수가 = float(row["매수가"])
            매수수량 = float(row["매수수량"])
            매수금액 = float(row["매수금액"])

            try:
                order_result = bitgetX.create_market_sell_order(
                    symbol=Ticker, amount=매수수량, params={"reduceOnly": True}
                )
            except Exception as e:
                print(f"[전체 청산 - 차수 {차수} 실패] {e}")
                continue

            실제체결가, 실제체결수량, 실제체결금액 = 체결가_조회(
                Ticker, order_result, fallback_price=현재가, fallback_qty=매수수량
            )
            if 실제체결수량 <= 0:
                print(f"⚠️ [전체 청산 - 차수 {차수} 미체결] 원장 기록 생략 (보유 유지)", flush=True)
                continue
            df, 매수금액 = _부분체결_원장분할(df, idx, 실제체결수량)
            매도슬리피지 = 슬리피지_계산(현재가, 실제체결가)

            매도금액 = 실제체결금액
            수수료 = 매도금액 * 수수료율
            실현손익 = 매도금액 - 매수금액 - 수수료
            수익률 = (실현손익 / 매수금액) * 100.0 if 매수금액 else 0.0

            # --- 변수로 누적 (max() 미사용) ---
            누적_추적기 += 실현손익
            현재누적 = 누적_추적기

            df.at[idx, "매도날짜"] = 지금()
            df.at[idx, "매도가"] = 실제체결가
            df.at[idx, "매도수량"] = 실제체결수량
            df.at[idx, "매도금액"] = 매도금액
            df.at[idx, "매도시현재가"] = 현재가
            df.at[idx, "매도슬리피지%"] = round(매도슬리피지, 4)
            df.at[idx, "수수료"] = 수수료
            df.at[idx, "실현손익"] = 실현손익
            df.at[idx, "수익률"] = 수익률
            df.at[idx, "누적실현손익"] = 현재누적
            df.at[idx, "청산유형"] = "전체청산"

            # [구글 시트 체결 기록] 청산이 모두 끝난 뒤 BATCH 로 한 번에 전송 (루프 중 HTTP 지연 제거)
            전체청산_레코드.append(_그리드_체결레코드(
                "SELL", Ticker, 차수, 실제체결가, 실제체결수량, fee=수수료, pnl=실현손익, pnl_pct=수익률,
                note=f"총수익 목표 달성 전체청산 | 미실현:0.0000 | 사이클:{사이클수익:+.4f} ({청산_회차}회차)",
                event="TOTAL_PROFIT_CLEAR"
            ))

            print(
                f"💸 [전체청산] {Ticker} 차수 {차수} | "
                f"체결가 {실제체결가:.{PRICE_LOG_DECIMALS}f} | "
                f"손익 {실현손익:+.4f} USDT | "
                f"누적 {현재누적:+.4f}",
                flush=True
            )

            청산_차수_수 += 1
            총_청산_손익 += 실현손익

        더미_마감_수 = _더미_미청산_일괄마감(df, 현재가, 누적_추적기, 청산유형="더미전체청산")
        if 더미_마감_수 > 0:
            print(f"✨ [전체청산 - 더미 일괄 마감] {Ticker} 더미 {더미_마감_수}건 수익 0.0 처리 완료", flush=True)

        매매기록저장(df, file_name)
        if 전체청산_레코드:
            _그리드_체결_일괄전송(전체청산_레코드)
        # 전체 청산 시 공백 복원 예약 주문 상태도 깔끔히 초기화
        공백복원_상태클리어(Ticker)

    if OFFSET_RESCUE_ENABLE and OFFSET_RESET_POOL_ON_CYCLE_CLEAR:
        try:
            _o_st = 구제적립금_상태로드(Ticker)
            _prev_o_pool = float(_o_st.get("offset_pool_usdt", 0.0))
            if _prev_o_pool > 0.0:
                _o_st["offset_pool_usdt"] = 0.0
                구제적립금_상태저장(Ticker, _o_st, sync=False)
                print(
                    f"🧹 [구제적립금 사이클 초기화] {Ticker} | 총수익 전체청산 완료 | "
                    f"{_prev_o_pool:.4f} → 0.0000 USDT",
                    flush=True,
                )
            봇_상태_동기화(Ticker, 현재가=현재가)
        except Exception as e:
            print(f"⚠️ [구제적립금 사이클 초기화 실패] {Ticker}: {e}", flush=True)

    # 청산 후 누적 (미청산 없으면 기존 누적_추적기 = 직전누적)
    청산후_누적 = float(누적_추적기)
    현재회차 = 총수익_사이클회차_조회(Ticker)

    # ── 5) 텔레그램 종합 알림 ──
    title_symbol = Ticker.split('/')[0]
    당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)
    try:
        telegram_alert.SendMessage(
            f"🎯 *[{title_symbol}_총 수익 목표 달성 - 전체 청산]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"🔁 사이클: `{현재회차}회차` 완료\n"
            f"💵 청산 시점가: `{현재가:.6f} USDT`\n"
            f"💰 청산 전 미실현: `{미실현:+.4f} USDT`\n"
            f"💼 청산 전 누적실현: `{누적실현:+.4f} USDT`\n"
            f"📌 청산 전 baseline: `{baseline:+.4f} USDT`\n"
            f"🎯 사이클 수익: `{사이클수익:+.4f} USDT` (목표 {TOTAL_PROFIT_TARGET_USDT})\n"
            f"📊 청산 전 총합: `{총합:+.4f} USDT`\n"
            f"📋 청산 차수: `{청산_차수_수}개`\n"
            f"💸 청산 시 실현손익: `{총_청산_손익:+.4f} USDT`\n"
            f"📌 청산 후 누적/새 baseline: `{청산후_누적:+.4f} USDT`\n"
            f"⚙️ 후속 동작: `{TOTAL_PROFIT_AFTER_LIQUIDATION}`\n"
            f"🕒 시간: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일손익라인}"
            f"━━━━━━━━━━━━━━━"
        )
    except Exception as e:
        print(f"[총수익 청산 알림 실패] {e}")

    # ── 6) 후속 동작 처리 ──
    if TOTAL_PROFIT_AFTER_LIQUIDATION == "STOP":
        총수익청산락_설정(
            Ticker,
            info=f"reason=STOP, cycle_pnl={사이클수익:.4f}, round={현재회차}, cleared={청산_차수_수}",
        )
        shutdown_requested = True
        print(f"⏹️ [후속동작=STOP] 봇 종료 진행. 락 파일 유지 → 재실행해도 매수 안 함.", flush=True)

    elif TOTAL_PROFIT_AFTER_LIQUIDATION == "PAUSE":
        총수익청산락_설정(
            Ticker,
            info=f"reason=PAUSE, cycle_pnl={사이클수익:.4f}, round={현재회차}, cleared={청산_차수_수}",
        )
        print(f"⏸️ [후속동작=PAUSE] 매매 정지. 모니터링/하트비트는 계속.", flush=True)

    elif TOTAL_PROFIT_AFTER_LIQUIDATION == "RESTART":
        # 다음 사이클은 청산 후 누적부터 다시 +목표 모아야 함 + 회차 +1
        다음회차 = 현재회차 + 1
        총수익_baseline_저장(Ticker, 청산후_누적, cycle_count=다음회차)
        print(
            f"🔄 [후속동작=RESTART] baseline={청산후_누적:+.4f} | "
            f"{현재회차}회차 → {다음회차}회차. 다음 폴링부터 1차 매수 재시작.",
            flush=True,
        )

    else:
        총수익청산락_설정(Ticker, info=f"reason=UNKNOWN({TOTAL_PROFIT_AFTER_LIQUIDATION}) → STOP")
        shutdown_requested = True
        print(f"⚠️ TOTAL_PROFIT_AFTER_LIQUIDATION='{TOTAL_PROFIT_AFTER_LIQUIDATION}' 알 수 없음 → STOP 처리", flush=True)

    return True


# ===============================
# 3음봉 조건 체크
# ===============================
def is_three_yin_candles(Ticker, timeframe):
    """
    최근 3개의 봉이 모두 음봉(종가 < 시가)인지 체크
    - 가장 최근 봉(아직 미완성)은 제외하고 그 이전 3개를 검사
    """
    try:
        ohlcv = bitgetX.fetch_ohlcv(Ticker, timeframe=timeframe, limit=5)
        if len(ohlcv) < 4:
            return False
        for i in range(2, 5):
            candle = ohlcv[-i]
            # candle: [timestamp, open, high, low, close, volume]
            if candle[4] >= candle[1]:  # 종가 >= 시가 → 양봉이거나 도지
                return False
        return True
    except Exception as e:
        print(f"[3음봉 체크 오류] {e}")
        return False


# ===============================
# RSI 계산 (Wilder's smoothing 방식)
# ===============================
def calculate_rsi(close_prices, period: int = 14) -> float:
    """종가 시계열로부터 RSI 값을 계산 (Wilder smoothing)."""
    if not isinstance(close_prices, pd.Series):
        close_prices = pd.Series(close_prices)
    if len(close_prices) < period + 1:
        return 0.0
    delta = close_prices.diff()
    gain = delta.clip(lower=0)
    loss = (-delta).clip(lower=0)
    # 첫 period개 변화량(인덱스 1..period) 단순평균 후, 그 다음 봉부터 평활
    avg_gain = float(gain.iloc[1:period + 1].mean())
    avg_loss = float(loss.iloc[1:period + 1].mean())
    rsi = 100.0 if avg_loss == 0 else 100.0 - (100.0 / (1.0 + (avg_gain / avg_loss)))
    for i in range(period + 1, len(close_prices)):
        avg_gain = (avg_gain * (period - 1) + float(gain.iloc[i])) / period
        avg_loss = (avg_loss * (period - 1) + float(loss.iloc[i])) / period
        rsi = 100.0 if avg_loss == 0 else 100.0 - (100.0 / (1.0 + (avg_gain / avg_loss)))
    return float(rsi)

def 최근_RSI(Ticker: str, timeframe: str = "5m", period: int = 14) -> float:
    """현재 시점의 RSI 값 반환 (오류 시 100.0 반환 → 매수 차단 효과)"""
    try:
        ohlcv = bitgetX.fetch_ohlcv(Ticker, timeframe=timeframe, limit=period + 100)
        if not ohlcv or len(ohlcv) < period + 1:
            return 100.0
        df_ohlcv = pd.DataFrame(ohlcv, columns=["timestamp", "open", "high", "low", "close", "volume"])
        return calculate_rsi(df_ohlcv["close"], period=period)
    except Exception as e:
        print(f"[RSI 계산 실패] {Ticker} / {e}")
        return 100.0


# ===============================
# 3-State Switching Engine: 5일선(MA5) MTF 지지선 이탈 기반 추세 라이딩
# ===============================
_ma5_cache: Dict[str, Dict[str, dict]] = {}
_trend_riding_state: Dict[str, dict] = {}

def _trend_riding_state_path(Ticker: str) -> str:
    """추세 라이딩 상태 파일 경로 (재기동 후에도 라이딩 상태 영속 유지)"""
    safe = Ticker.replace("/", "_").replace(":", "_")
    base_dir = "/var/autobot/bitget_grid" if os.path.exists("/var/autobot/bitget_grid") else "."
    return os.path.join(base_dir, f".{safe}_trend_riding.json")

def 추세라이딩_상태로드(Ticker: str) -> dict:
    """메모리 캐시 우선 조회, 최초 호출 시 로컬 JSON 상태 파일에서 복원"""
    if Ticker in _trend_riding_state:
        return _trend_riding_state[Ticker]
    default_state = {"is_riding": False, "entered_at": 0.0}
    path = _trend_riding_state_path(Ticker)
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and "is_riding" in data:
                default_state["is_riding"] = bool(data.get("is_riding", False))
                default_state["entered_at"] = float(data.get("entered_at", 0.0) or 0.0)
        except Exception as e:
            print(f"[추세라이딩 상태 로드 실패] {e}")
    _trend_riding_state[Ticker] = default_state
    return default_state

def 추세라이딩_상태저장(Ticker: str, state: dict) -> None:
    """추세 라이딩 상태 메모리 및 로컬 JSON 원자적(Atomic) 저장 + 대시보드 즉시 동기화"""
    _trend_riding_state[Ticker] = state
    try:
        path = _trend_riding_state_path(Ticker)
        base_dir = os.path.dirname(path)
        if base_dir and not os.path.exists(base_dir):
            os.makedirs(base_dir, exist_ok=True)
        tmp = path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(state, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
        try:
            봇_상태_동기화(Ticker)
        except Exception:
            pass
    except Exception as e:
        print(f"[추세라이딩 상태 저장 실패] {e}")

def 이동평균_조회(Ticker: str, timeframe: str = MA_TIMEFRAME) -> Tuple[float, float, bool]:
    """
    지정 타임프레임(1d, 4h, 1h)의 5선(MA5) 계산 및 캐싱
    [반환] (ma_today, ma_yesterday, is_rising)
    """
    now = time.time()
    ticker_cache = _ma5_cache.setdefault(Ticker, {})
    cached = ticker_cache.get(timeframe)
    if timeframe == "1h":
        cache_ttl = MA_1H_CACHE_SECONDS
    elif timeframe == "4h":
        cache_ttl = MA_4H_CACHE_SECONDS
    else:
        cache_ttl = MA_CACHE_SECONDS

    if cached and (now - cached["time"] < cache_ttl):
        return cached["ma_today"], cached["ma_yesterday"], cached["is_rising"]

    try:
        ohlcv = bitgetX.fetch_ohlcv(Ticker, timeframe=timeframe, limit=MA_PERIOD + 2)
        if not ohlcv or len(ohlcv) < MA_PERIOD + 1:
            return (cached["ma_today"], cached["ma_yesterday"], cached["is_rising"]) if cached else (0.0, 0.0, False)

        # 직전 완결봉 기준 5개 봉 종가 평균 (인덱스 -6 ~ -2)
        ma_yesterday = sum(float(c[4]) for c in ohlcv[-(MA_PERIOD + 1):-1]) / float(MA_PERIOD)
        # 현재 진행 중 봉 포함 5개 봉 종가 평균 (인덱스 -5 ~ -1)
        ma_today = sum(float(c[4]) for c in ohlcv[-MA_PERIOD:]) / float(MA_PERIOD)

        is_rising = ma_today > ma_yesterday
        ticker_cache[timeframe] = {
            "time": now,
            "is_rising": is_rising,
            "ma_today": ma_today,
            "ma_yesterday": ma_yesterday,
        }
        return ma_today, ma_yesterday, is_rising
    except Exception as e:
        print(f"[MA5({timeframe}) 계산 실패] {Ticker} / {e}")
        if cached:
            return cached["ma_today"], cached["ma_yesterday"], cached["is_rising"]
        return 0.0, 0.0, False

def is_ma5_rising(Ticker: str) -> bool:
    """1시간봉 5선 상승 여부 (하위 호환)"""
    _, _, is_rising = 이동평균_조회(Ticker, timeframe=MA_TIMEFRAME)
    return is_rising

def 현재_MA5_정보(Ticker: str, timeframe: str = MA_TIMEFRAME) -> Tuple[float, float, bool]:
    """캐시된 ma_today, ma_yesterday, is_rising 반환 (모니터링용)"""
    return 이동평균_조회(Ticker, timeframe=timeframe)

def 추세라이딩_상태체크(Ticker: str, 현재가: float) -> Tuple[bool, bool]:
    """
    1시간봉(1h) 5MA 지지선 이탈 필터가 적용된 추세 라이딩(상태 2) 활성 여부 판정
    [반환] (라이딩_중: bool, 방금_꺾임: bool)
    
    1. 진입 조건 (1시간봉 5MA 단독):
       - 1시간봉 5MA 상승 중 (ma_1h_today > ma_1h_prev)
       - AND 현재가가 1시간봉 5MA 지지선 이상 (현재가 >= ma_1h_today) -> 진입 즉시 튕겨나감(핑퐁) 방지
    
    2. 종료(꺾임) 조건 (1시간봉 5MA 단독):
       - 현재가 < 1시간봉 5MA * (1 - TREND_EXIT_BUFFER_PCT/100) [기본 0.995]
       - 이탈 시 즉시 상태 2 종료 -> 방금_꺾임=True 반환 (청산/수비 검사 진입)
    """
    now = time.time()
    state = 추세라이딩_상태로드(Ticker)
    ma_1h_today, ma_1h_prev, rising_1h = 이동평균_조회(Ticker, timeframe=MA_TIMEFRAME)
    title_symbol = Ticker.split('/')[0]

    buffer_multiplier = 1.0 - (TREND_EXIT_BUFFER_PCT / 100.0)

    if not state["is_riding"]:
        # 진입: 1시간봉 5MA 상승 + 현재가가 1시간봉 5MA 지지선 이상
        if rising_1h and ma_1h_today > 0 and 현재가 >= ma_1h_today:
            state["is_riding"] = True
            state["entered_at"] = now
            추세라이딩_상태저장(Ticker, state)
            이탈기준_1h = ma_1h_today * buffer_multiplier
            msg = (
                f"🚀 *[{title_symbol}_추세 라이딩 진입]*\n"
                f"━━━━━━━━━━━━━━━\n"
                f"📊 *종목*: `{Ticker}`\n"
                f"📈 *1시간 5MA*: 상승 전환 (`{ma_1h_today:.4f} > {ma_1h_prev:.4f}`)\n"
                f"📌 *현재가*: `{현재가:.4f} USDT`\n"
                f"🛡️ *종료 조건*: 1시간봉 5MA -{TREND_EXIT_BUFFER_PCT}% 이탈 시 (`{이탈기준_1h:.4f} USDT` 하회)\n"
                f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                f"━━━━━━━━━━━━━━━"
            )
            telegram_alert.SendMessage(msg)
            print(
                f"🚀 [{title_symbol}] 1시간봉 5MA 상승 & 안착 -> 상태 2 [추세 라이딩] 진입 "
                f"(종료조건: 1시간봉 5MA -{TREND_EXIT_BUFFER_PCT}% 이탈, 기준선 {이탈기준_1h:.4f})",
                flush=True
            )
            return True, False
        return False, False
    else:
        # 이미 상태 2(라이딩) 중인 경우
        if ma_1h_today <= 0:
            return True, False

        # 검증: 1시간봉 5MA 지지선 이탈 (-0.5%) 확인
        이탈기준_1h = ma_1h_today * buffer_multiplier
        if 현재가 < 이탈기준_1h:
            state["is_riding"] = False
            state["entered_at"] = 0.0
            추세라이딩_상태저장(Ticker, state)
            사이클_라인 = ""
            if TOTAL_PROFIT_TARGET_ENABLE:
                try:
                    _, _, _, _, 사이클_val = 총수익_계산(Ticker, 현재가)
                    사이클_라인 = f"💰 *사이클 순익*: `{사이클_val:+.4f} USDT` (목표 {TOTAL_PROFIT_TARGET_USDT} USDT)\n"
                except Exception:
                    pass
            _exit_action_desc = (
                f"종료 시점 기준 트레일링 가동 (1차+{TRAIL_STAGE1_PCT}% 보존 / 2차+{TRAIL_STAGE2_PCT}% 고점-{TRAIL_DISTANCE_PCT}%)"
                if TREND_RIDING_EXIT_SELL_MODE == "TRAILING"
                else f"종료 시점 기준 +{TRAIL_STAGE1_PCT}% 이상 차수 즉시 매도 및 그리드 매도 재개"
            )
            exit_msg = (
                f"🛑 *[{title_symbol}_추세 라이딩 종료]*\n"
                f"━━━━━━━━━━━━━━━\n"
                f"📊 *종목*: `{Ticker}`\n"
                f"📉 *1시간 5MA*: 이탈 (`{현재가:.4f} < {이탈기준_1h:.4f}`, 5MA `{ma_1h_today:.4f}`)\n"
                f"📌 *현재가*: `{현재가:.4f} USDT`\n"
                f"🛡️ *종료 조건*: 1시간봉 5MA -{TREND_EXIT_BUFFER_PCT}% 이탈 충족\n"
                f"{사이클_라인}"
                f"🔄 *후속 조치*: {_exit_action_desc}\n"
                f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                f"━━━━━━━━━━━━━━━"
            )
            try:
                telegram_alert.SendMessage(exit_msg)
            except Exception as e:
                print(f"[추세 라이딩 종료 알림 오류] {e}")
            print(
                f"📉 [{title_symbol}] 1시간봉 5MA 지지선(-{TREND_EXIT_BUFFER_PCT}%) 이탈 감지 "
                f"(현재가 {현재가:.4f} < 1시간기준 {이탈기준_1h:.4f}) -> 추세 라이딩 종료",
                flush=True
            )
            return False, True

        # 지지선 유지 중: 라이딩 지속
        return True, False


def _잔고부족_매수실패_처리(
    Ticker: str,
    현재가: float,
    차수: int,
    config: Dict[str, Any],
    df: pd.DataFrame,
    target_price_val: Optional[float],
    used_rebase: bool,
    rebase_mode: str,
    err: Exception,
    reserve_info: Optional[Dict[str, Any]] = None,
) -> None:
    """매수 주문 중 잔고 부족 또는 외부전략 유보금 보호 차단 시 공통 폴백 처리"""
    if used_rebase:
        if GAP_CUT_MODE in ("NO_CUT_WITH_DUMMY", "NEVER") or reserve_info is not None:
            tag = "유보금 보호 가상 Rebase 전환" if reserve_info is not None else "무손절 가상 Rebase 전환"
            print(f"⚠️ [Rebase {tag}] {err}", flush=True)
            _가상_rebase_공백복원_처리(
                Ticker, 현재가, 차수, config, rebase_mode, reserve_info=reserve_info
            )
            return
        if GAP_RECONSTRUCTION_ENABLE:
            print(f"⚠️ [Rebase 증거금 부족] 비상 선(先)손절 자가치유 롤다운 가동: {err}", flush=True)
            if 비상_증거금확보_쿨링공백복원_실행(Ticker, 현재가, 차수, config, rebase_mode):
                return

    if int(차수) == 1:
        now_ts = time.time()
        if now_ts - _last_level1_insufficient_ts.get(Ticker, 0.0) >= 60.0:
            _last_level1_insufficient_ts[Ticker] = now_ts
            skip_tag = "유보금 보호" if reserve_info is not None else "증거금/잔고 부족"
            print(
                f"⚠️ [1차 {skip_tag} - 원장 미기록 스킵] {Ticker} "
                f"(입금/잔고 확보 시 즉시 1차 실매수 진입): {err}",
                flush=True
            )
        return

    log_tag = "떨사오팔 유보금 보호" if reserve_info is not None else "증거금/잔고 부족"
    print(f"⚠️ [{log_tag}] {Ticker} {차수}차 더미 매수 원장 기록 (트리거 현재가 {현재가:.6f}): {err}")
    file_name = trade_config[Ticker]["file_name"]
    df, is_new_dummy = _더미매수_원장추가(
        df, file_name, Ticker, 차수, float(현재가), buy_type="일반매수"
    )
    총시도수 = 최근매수횟수(df, BUY_COOLDOWN_WINDOW_SEC)
    if is_new_dummy:
        더미매수_텔레그램알림(
            Ticker, 차수, float(현재가), config, 총시도수,
            buy_type="일반매수", reserve_info=reserve_info
        )
        봇_상태_동기화(Ticker, 현재가=float(현재가))

    # 오직 40분 내 5회 급락 시에만 발동! (완만 하락형 제외)
    if BUY_COOLDOWN_ENABLE:
        if 총시도수 >= BUY_COOLDOWN_BUY_COUNT and not 쿨링여부(Ticker):
            쿨링시작(Ticker)
            until = 지금() + timedelta(seconds=BUY_COOLDOWN_PAUSE_SEC)
            title_symbol = Ticker.split('/')[0]
            if GAP_CUT_MODE == "NO_CUT_WITH_DUMMY" or reserve_info is not None:
                resume_desc = "무손절 가상 Rebase 더미 + 공백 예약 (잔고 회복 시 실매수 복귀)"
            elif GAP_CUT_MODE == "NEVER":
                resume_desc = "손절 없이 더미 매수 추적 유지"
            else:
                resume_desc = "비상 자가치유 롤다운 (가상 계산 ➔ 상위 손절 ➔ 증거금 확보 ➔ Rebase 실체결)"

            cool_cause = (
                "떨사오팔 유보금 보호 중 급락 연쇄 시도 감지"
                if reserve_info is not None
                else "증거금 부족 중 급락 연쇄 시도 감지"
            )
            cool_title = "유보금보호 매수 쿨링 발동" if reserve_info is not None else "비상 증거금부족 매수 쿨링 발동"
            cool_msg = (
                f"🚨 *[{title_symbol}_{cool_title}]* 🚨\n"
                f"━━━━━━━━━━━━━━━\n"
                f"📊 *종목*: `{Ticker}`\n"
                f"⚠️ *원인*: {cool_cause}\n"
                f"🔢 *최근 {BUY_COOLDOWN_WINDOW_SEC // 60}분 고유차수*: `{총시도수}개` (기준 {BUY_COOLDOWN_BUY_COUNT}개)\n"
                f"⏸ *매수 금지*: `{BUY_COOLDOWN_PAUSE_SEC // 60}분` (~{until.strftime('%H:%M:%S')})\n"
                f"✅ *매도*: 계속 동작\n"
                f"📌 *재개 시*: {resume_desc}\n"
                f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                f"━━━━━━━━━━━━━━━"
            )
            telegram_alert.SendMessage(cool_msg)
            print(f"🚨 비상 쿨링 발동 - {Ticker} 잔고부족 급락 40분 내 {총시도수}회 시도 감지", flush=True)


# ===============================
# 매수 실행 함수
# ===============================
def 매수실행(Ticker: str, 현재가: float):
    """
    그리드 매수 로직
    - 1차: 즉시매수허용 또는 RSI 조건 충족 시 진입
    - 2차+: 직전 차수 매수가 기준 % 하락 시 진입
      (쿨링 해제 후 rebase 중이면 하이브리드:
       현재가 > A → 즉시, ≤ A → 저점 대비 |매수간격|% 반등)
    - 한 번의 폴링에서는 최대 1개 차수만 진입 (break)
    - 다수 매수 시 쿨링 + 재개 후 하이브리드 rebase
    - 총 수익 청산 락 / 쿨링 중이면 매수 차단
    """
    if 총수익청산락_여부(Ticker):
        return

    # 공백 복원 예약 매수 목표가 도달 감시 (도달 시 시장가 매수 및 동적 정렬)
    if 공백복원_예약매수_감시(Ticker, 현재가):
        return

    # 공백 복원 예약 대기 여부 확인 (예약 대기 중 일반 루프의 공백 차수 침범 방지 및 직전 예약 차수 반영)
    has_pending_gap_orders, next_gap_level, next_gap_target_price, pending_gap_levels = 공백복원_예약차수_조회(Ticker)

    # 쿨링 중이면 매수만 차단 (매도는 별도)
    if 쿨링여부(Ticker):
        return

    # 쿨링 만료 직후: 해제 기준가 A + 저점 초기화
    if 쿨링_rebase_적용(Ticker, 현재가):
        title_symbol = Ticker.split('/')[0]
        msg = (
            f"⏳ *[{title_symbol}_매수 쿨링 해제]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"📌 *기준가 A*: `{현재가:.6f} USDT`\n"
            f"📈 *> A*: 즉시 다음 차수 1회\n"
            f"📉 *≤ A*: 저점 트레일 → 저점 대비 |매수간격|% 반등 시 1회\n"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"━━━━━━━━━━━━━━━"
        )
        telegram_alert.SendMessage(msg)
        print(
            f"⏳ 쿨링 해제 - {Ticker} 기준가 A={현재가:.{PRICE_LOG_DECIMALS}f} "
            f"(하이브리드: >A 즉시 / ≤A 저점 반등)",
            flush=True
        )

    # ≤A 구간: 저점 하향 갱신
    쿨링_rebase_저점갱신(Ticker, 현재가)

    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)
    if 현재가 <= 0:
        return

    rebase_A = 쿨링_rebase_앵커조회(Ticker)
    rebase_mode = ""

    open_levels = df[df["매도날짜"].isnull()]["차수"] if (df is not None and not df.empty and "매도날짜" in df.columns) else pd.Series(dtype=int)
    max_open_level = int(open_levels.max()) if not open_levels.empty else 0

    for 차수, config in trade_config[Ticker]["grid_config"].items():
        if not df[(df["차수"] == 차수) & (df["매도날짜"].isnull())].empty:
            continue

        # 공백 복원 예약이 대기 중일 때, 대기 중인 공백 예약 차수는 일반 하향 매수 차단
        # 단, 이미 복원 완료된 하단 차수 및 그 아래 차수(차수 > next_gap_level)는 정상적인 하락 매수/더미 매수 진행
        if has_pending_gap_orders and (
            차수 in pending_gap_levels
            or (next_gap_level > 0 and 차수 <= next_gap_level)
        ):
            continue

        if 차수 == 1:
            if (not 재진입여부) and 재진입차단여부(Ticker):
                print(f"🚫 1차 매수 차단: 재진입 차단 활성화")
                continue
            if OFFSET_RESCUE_ENABLE and OFFSET_EMPTY_REENTRY_COOLDOWN_SEC > 0:
                _o_st = 구제적립금_상태로드(Ticker)
                _reentry_until = float(_o_st.get("empty_reentry_until", 0.0) or 0.0)
                if _reentry_until > time.time():
                    continue
            if 즉시매수허용:
                rsi_val = 최근_RSI(Ticker, RSI_TIMEFRAME, RSI_PERIOD)
                가격조건 = True
            else:
                rsi_val = 최근_RSI(Ticker, RSI_TIMEFRAME, RSI_PERIOD)
                가격조건 = rsi_val <= RSI_THRESHOLD
                if not 가격조건:
                    print(f"🚫 매수 미실행: RSI 미충족 (RSI {rsi_val:.2f} > {RSI_THRESHOLD})")
                    continue
        else:
            prev_open = df[(df["차수"] == 차수 - 1) & (df["매도날짜"].isnull())]
            if prev_open.empty:
                # 대기 중인 직전 공백 복원 예약 차수 확인 (더미 차수도 원장 df에 있으므로 prev_open에서 자동 조회)
                if has_pending_gap_orders and (차수 - 1) == next_gap_level and next_gap_target_price > 0:
                    기준가 = float(next_gap_target_price)
                else:
                    continue
            else:
                기준가 = float(prev_open.iloc[-1]["매수가"])

            if rebase_A is not None:
                A = float(rebase_A)
                if 현재가 > A:
                    가격조건 = True
                    rebase_mode = "즉시(>A)"
                else:
                    low = 쿨링_rebase_저점조회(Ticker)
                    if low is None:
                        continue
                    bounce = abs(float(config["매수간격"]))
                    target_price = float(low) * (1 + bounce / 100.0)
                    가격조건 = 현재가 >= target_price
                    rebase_mode = f"저점반등(low={float(low):.6f}, tgt={target_price:.6f})"
                if not 가격조건:
                    continue
            else:
                target_price = 기준가 * (1 + float(config["매수간격"]) / 100.0)
                가격조건 = 현재가 <= target_price
                if not 가격조건:
                    continue

        삼음봉조건 = is_three_yin_candles(Ticker, THREE_YIN_CANDLE_TIMEFRAME)
        음봉전용 = 차수 in 음봉전용차수

        if 음봉전용:
            매수트리거 = 삼음봉조건
        elif 차수 in THREE_YIN_CANDLE_APPLY_LEVELS:
            if THREE_YIN_CANDLE_CONDITION_TYPE.upper() == "AND":
                매수트리거 = 가격조건 and 삼음봉조건
            else:
                매수트리거 = 가격조건 or 삼음봉조건
        else:
            매수트리거 = 가격조건

        if not 매수트리거:
            continue

        has_open = not df[df["매도날짜"].isnull()].empty
        used_rebase = (rebase_A is not None) and (차수 > 1 or has_open)
        buy_cost = float(config["매수금액"])

        수량 = USDT금액을_수량으로변환(Ticker, buy_cost, 현재가)
        if 수량 == 0.0:
            print(f"🚫 매수 미실행: 최소 수량 미만")
            continue
        _tgt_px = target_price if (차수 > 1 and "target_price" in locals()) else None

        if EXTERNAL_RESERVE_ENABLE:
            check_res = 매수가능_유보금_사전점검(Ticker, 현재가, buy_cost)
            if check_res["status"] == "SKIP_RETRY":
                return
            if check_res["status"] == "BLOCK_DUMMY":
                _잔고부족_매수실패_처리(
                    Ticker, 현재가, 차수, config, df, _tgt_px, used_rebase, rebase_mode,
                    RuntimeError(check_res["reason"]), reserve_info=check_res
                )
                return
        elif used_rebase and (GAP_RECONSTRUCTION_ENABLE or GAP_CUT_MODE in ("NO_CUT_WITH_DUMMY", "NEVER")):
            # Rebase 진입 시 잔고 부족 사전 점검 (외부 유보금 보호 비활성 시 기존 Rebase 점검 유지)
            free_usdt = 거래소_USDT_잔고조회()
            if free_usdt is not None and free_usdt < (buy_cost * 0.9):
                if GAP_CUT_MODE in ("NO_CUT_WITH_DUMMY", "NEVER"):
                    print(
                        f"⚠️ [무손절 가상 Rebase 전환] 가용 USDT({free_usdt:.2f}) < 매수필요금액({buy_cost:.2f}) "
                        f"➔ 상위 손절 없이 가상 Rebase 더미 + 공백 예약 전환",
                        flush=True
                    )
                    _가상_rebase_공백복원_처리(Ticker, 현재가, 차수, config, rebase_mode)
                    return
                print(
                    f"⚠️ [비상 롤다운 감지] 가용 USDT({free_usdt:.2f}) < 매수필요금액({buy_cost:.2f}) "
                    f"➔ 선(先) 손절 비상 자가치유 롤다운 가동!",
                    flush=True
                )
                if 비상_증거금확보_쿨링공백복원_실행(Ticker, 현재가, 차수, config, rebase_mode):
                    break

        try:
            order_result = bitgetX.create_market_buy_order(
                symbol=Ticker, amount=수량, params={"reduceOnly": False}
            )
        except ccxt.InsufficientFunds as e:
            _잔고부족_매수실패_처리(Ticker, 현재가, 차수, config, df, _tgt_px, used_rebase, rebase_mode, e)
            return
        except ccxt.ExchangeError as e:
            err_msg = str(e).lower()
            if any(k in err_msg for k in ["insufficient", "margin", "balance"]):
                _잔고부족_매수실패_처리(Ticker, 현재가, 차수, config, df, _tgt_px, used_rebase, rebase_mode, e)
                return
            print(f"[매수 거래소 오류] {e}")
            continue
        except Exception as e:
            print(f"[매수 주문 실패] {e}")
            continue

        실제체결가, 실제체결수량, 실제체결금액 = 체결가_조회(
            Ticker, order_result, fallback_price=현재가, fallback_qty=수량
        )
        if 실제체결수량 <= 0:
            print(f"⚠️ [매수 미체결] {Ticker} 차수 {차수} → 원장 기록 없이 다음 폴링 재시도", flush=True)
            continue
        매수슬리피지 = 슬리피지_계산(현재가, 실제체결가)

        # rebase로 진입했으면 앵커/저점 제거 → 이후 차수는 직전 체결가 기준
        if used_rebase:
            쿨링_rebase_클리어(Ticker)
            rebase_A = None
            if GAP_RECONSTRUCTION_ENABLE:
                쿨링공백복원_실행(
                    Ticker,
                    실제체결가,
                    실제체결수량,
                    실제체결금액,
                    매수슬리피지
                )
                break

        new_row = pd.DataFrame([{
            "종목": Ticker,
            "차수": 차수,
            "매수날짜": 지금(),
            "매수가": 실제체결가,
            "매수수량": 실제체결수량,
            "매수금액": 실제체결금액,
            "매수시현재가": 현재가,
            "매수슬리피지%": round(매수슬리피지, 4),
            "최고수익률": 0.0,
            "매수유형": "바닥Rebase" if used_rebase else "일반매수",
        }])
        df = pd.concat([df, new_row], ignore_index=True)
        매매기록저장(df, file_name)

        title_symbol = Ticker.split('/')[0]
        다음차 = 차수 + 1
        다음매수가 = 0.0
        다음목표가설명 = "없음"
        if 다음차 in trade_config[Ticker]["grid_config"]:
            다음간격 = float(trade_config[Ticker]["grid_config"][다음차]["매수간격"])
            다음매수가 = 실제체결가 * (1 + 다음간격 / 100.0)
            다음목표가설명 = f"{다음매수가:.6f} USDT (직전 체결가 기준)"

        if TRAILING_ENABLE:
            매도안내 = (
                f"🎯 *트레일링 매도*: 1차보존`+{TRAIL_STAGE1_PCT}%` / "
                f"2차활성`+{TRAIL_STAGE2_PCT}%`(고점`-{TRAIL_DISTANCE_PCT}%`)\n"
            )
        else:
            매도안내 = (
                f"🎯 *목표 매도가*: "
                f"`{실제체결가 * (1 + config['매도간격'] / 100.0):.6f} USDT`\n"
            )

        rebase_note = f" (rebase {rebase_mode})" if used_rebase and rebase_mode else (
            " (rebase 하이브리드 진입)" if used_rebase else ""
        )
        이유 = f"가격조건={가격조건}, 삼음봉={삼음봉조건}, 음봉전용={음봉전용}{rebase_note}"
        손익블록 = ""
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                손익블록 = 총수익_텔레그램라인(Ticker, 현재가)
            except Exception as e:
                print(f"[매수 텔레그램 - 총수익 추가 실패] {e}")

        총시도수 = 최근매수횟수(df, BUY_COOLDOWN_WINDOW_SEC)
        보유금라인 = 보유금_텔레그램라인(Ticker, df)
        당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)
        message = (
            f"🚨*[{title_symbol}_그리드롱 진입 완료]*🚨\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"🔢 *차수*: `{차수}`\n"
            f"💵 *시장가*: `{현재가:.6f} USDT`\n"
            f"🎯 *실제 체결가*: `{실제체결가:.6f} USDT`\n"
            f"📐 *슬리피지*: `{매수슬리피지:+.4f}%`\n"
            f"📦 *체결수량*: `{실제체결수량}`\n"
            f"💰 *체결금액*: `{실제체결금액:.6f} USDT`\n"
            f"🔢 *최근 {BUY_COOLDOWN_WINDOW_SEC // 60}분 누적*: `{총시도수} / {BUY_COOLDOWN_BUY_COUNT}개` ({BUY_COOLDOWN_BUY_COUNT}개 도달 시 쿨링)\n"
            f"{손익블록}"
            f"{보유금라인}"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일손익라인}"
            f"━━━━━━━━━━━━━━━"
        )

        telegram_alert.SendMessage(message)

        # [구글 시트 체결 기록 전송 추가] (대시보드 실시간 일치화 메트릭 동봉)
        미실현_val, _, _, _, 사이클_val = 0.0, 0.0, 0.0, 0.0, 0.0
        회차_val = 1
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                미실현_val, _, _, _, 사이클_val = 총수익_계산(Ticker, 현재가)
                회차_val = 총수익_사이클회차_조회(Ticker)
            except Exception as e:
                print(f"[매수 시트전송 - 총수익 계산 실패] {e}")

        sheet_logger.log_trade(
            action="BUY",
            symbol=Ticker,
            level=f"{차수}차",
            price=실제체결가,
            amount=실제체결수량,
            note=f"그리드 분할 매수 체결 (슬리피지 {매수슬리피지:+.4f}%) | 미실현:{미실현_val:+.4f} | 사이클:{사이클_val:+.4f} ({회차_val}회차)"
        )
        봇_상태_동기화(Ticker)  # 보유 차수 스냅샷(open_lots) 갱신

        print(
            f"✅ 매수 완료 - {Ticker} 차수 {차수} | "
            f"체결가 {실제체결가:.{PRICE_LOG_DECIMALS}f} "
            f"(시장가 {현재가:.{PRICE_LOG_DECIMALS}f}, 슬리피지 {매수슬리피지:+.4f}%)"
            f"{' | rebase ' + rebase_mode if used_rebase else ''}",
            flush=True
        )

        # 급락 연쇄 매수 쿨링 체크 (여기 도달 시 쿨링 중이 아님)
        if BUY_COOLDOWN_ENABLE:
            if 총시도수 >= BUY_COOLDOWN_BUY_COUNT:
                쿨링시작(Ticker)
                until = 지금() + timedelta(seconds=BUY_COOLDOWN_PAUSE_SEC)
                cool_msg = (
                    f"🧊 *[{title_symbol}_매수 쿨링 발동]*\n"
                    f"━━━━━━━━━━━━━━━\n"
                    f"📊 *종목*: `{Ticker}`\n"
                    f"🔢 *최근 {BUY_COOLDOWN_WINDOW_SEC // 60}분 고유차수*: `{총시도수}개` "
                    f"(기준 {BUY_COOLDOWN_BUY_COUNT}개)\n"
                    f"⏸ *매수 금지*: `{BUY_COOLDOWN_PAUSE_SEC // 60}분` "
                    f"(~{until.strftime('%H:%M:%S')})\n"
                    f"✅ *매도*: 계속 동작\n"
                    f"📌 *재개 시*: >A 즉시 / ≤A 저점 반등 하이브리드\n"
                    f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                    f"━━━━━━━━━━━━━━━"
                )
                telegram_alert.SendMessage(cool_msg)
                print(
                    f"🧊 쿨링 발동 - {Ticker} 최근 고유차수 {총시도수}개 / "
                    f"{BUY_COOLDOWN_PAUSE_SEC // 60}분 매수 금지",
                    flush=True
                )

        break


# ===============================
# 매도 실행 함수
# ===============================
_last_riding_peak_sync: Dict[str, float] = {}

# --- 매도 안전장치 상태 (이상 틱 / 하한 가드) ---
_직전_정상가: Dict[str, float] = {}        # 이상 틱 판정 기준가 (직전 정상 폴링가)
_이상틱_연속: Dict[str, int] = {}          # 이상 틱 연속 횟수 (같은 가격대 기준)
_이상틱_후보가: Dict[str, float] = {}       # 연속 판정용 새 가격대 후보
_보류된_라이딩종료: Dict[str, bool] = {}   # 이상 틱 보류 중 발생한 exit_riding 이월
_last_spike_log: Dict[str, float] = {}
_last_floor_guard_alert: Dict[str, float] = {}
_last_floor_guard_set: Dict[str, str] = {}


def _이상틱_판정(Ticker: str, 현재가: float) -> bool:
    """
    직전 정상가 대비 ±SPIKE_TICK_PCT 초과 틱이면 True(보류) 반환.
    같은 이상 가격대가 SPIKE_CONFIRM_TICKS회 연속되면 정상 시세로 인정(기준가 갱신)하고 False 반환.
    """
    if SPIKE_TICK_PCT <= 0 or 현재가 <= 0:
        return False
    base = float(_직전_정상가.get(Ticker, 0.0) or 0.0)
    if base <= 0:
        _직전_정상가[Ticker] = float(현재가)
        _이상틱_연속[Ticker] = 0
        return False
    변동률 = abs(현재가 / base - 1.0) * 100.0
    if 변동률 <= SPIKE_TICK_PCT:
        _직전_정상가[Ticker] = float(현재가)
        _이상틱_연속[Ticker] = 0
        return False
    cand = float(_이상틱_후보가.get(Ticker, 0.0) or 0.0)
    if cand > 0 and abs(현재가 / cand - 1.0) * 100.0 <= SPIKE_TICK_PCT:
        cnt = int(_이상틱_연속.get(Ticker, 0)) + 1   # 같은 새 가격대 유지
    else:
        cnt = 1                                           # 새 가격대 후보 등장 (급등↔급락 널뛰기는 누적 안 됨)
    _이상틱_후보가[Ticker] = float(현재가)
    _이상틱_연속[Ticker] = cnt
    if cnt >= max(1, int(SPIKE_CONFIRM_TICKS)):
        print(
            f"✅ [이상 틱 해제] {Ticker} 새 가격대 {현재가:.{PRICE_LOG_DECIMALS}f} {cnt}회 연속 → 정상 시세로 인정 "
            f"(기준 {base:.{PRICE_LOG_DECIMALS}f}, {변동률:+.2f}%)",
            flush=True
        )
        _직전_정상가[Ticker] = float(현재가)
        _이상틱_연속[Ticker] = 0
        return False
    if time.time() - _last_spike_log.get(Ticker, 0.0) >= 60.0:
        _last_spike_log[Ticker] = time.time()
        print(
            f"⚡ [이상 틱 보류] {Ticker} 현재가 {현재가:.{PRICE_LOG_DECIMALS}f} / 직전 정상가 {base:.{PRICE_LOG_DECIMALS}f} "
            f"({변동률:.2f}% > {SPIKE_TICK_PCT}%) → 고점 갱신·매도 판정 보류 ({cnt}/{SPIKE_CONFIRM_TICKS})",
            flush=True
        )
    return True


def _그리드_매도주문(Ticker: str, 수량: float, 현재가: float, 매수가: float) -> Optional[dict]:
    """
    그리드 익절 매도 주문 (reduceOnly).
    - LIMIT_IOC: 지정가 = max(현재가×(1-MAX_SELL_SLIPPAGE_PCT%), 매수가×(1+MIN_SELL_PROFIT_PCT%))
                 → 호가 공백 시 낮은 가격 체결 차단, 남는 수량은 즉시 취소
    - MARKET   : 기존 시장가
    """
    if str(SELL_ORDER_MODE).upper() == "LIMIT_IOC":
        limit_px = 현재가 * (1.0 - float(MAX_SELL_SLIPPAGE_PCT) / 100.0)
        if MIN_SELL_PROFIT_PCT > 0 and 매수가 > 0:
            limit_px = max(limit_px, 매수가 * (1.0 + float(MIN_SELL_PROFIT_PCT) / 100.0))
        try:
            limit_px = float(bitgetX.price_to_precision(Ticker, limit_px))
        except Exception:
            pass
        return bitgetX.create_order(
            Ticker, "limit", "sell", 수량, limit_px,
            params={"reduceOnly": True, "timeInForce": "IOC"}
        )
    return bitgetX.create_market_sell_order(
        symbol=Ticker, amount=수량, params={"reduceOnly": True}
    )
_processed_manual_cmd_ids: Dict[str, float] = {}
_pending_manual_cmds_by_ticker: Dict[str, List[Dict[str, Any]]] = {}


def 매도실행(Ticker: str, 현재가: float, riding_mode: str = None, exit_riding: bool = False) -> bool:
    """
    그리드 매도 로직
    - TRAILING_ENABLE: 2단계 하이브리드 트레일링
      · 1단계 (+TRAIL_STAGE1_PCT ~ +TRAIL_STAGE2_PCT 미만): 1.0% 이하 하회 시 보존 매도
      · 2단계 (+TRAIL_STAGE2_PCT 이상): 고점 대비 TRAIL_DISTANCE_PCT 하락 시 청산
    - TRAILING_ENABLE=False: 매도간격 고정 목표가 청산
    - riding_mode: 추세 라이딩 중 매도 제어 모드
      · None          : 일반 그리드 모드 (TRAILING_ENABLE 기준 그대로 적용)
      · "PROFIT_RATIO": 라이딩 중 고점 +1.5% 이상 시 max(+1.0%, 고점 × 70%) 동적 보존 매도선 적용
      · "STEP_LOCK"   : 라이딩 중 2.0% 단위(+0.4%p 버퍼) 계단식 상향 보존 매도선 적용
      · "STAGE1_ONLY" : 라이딩 중, 최고수익률이 +1.0% 이상 찍은 차수가 +1.0% 이하로 하회 시에만 매도
      · "ALL"         : 라이딩 중, 1단계(1.0%) + 2단계(고점-0.2%) 모두 허용
    - exit_riding: 추세 라이딩 방금 종료(방금_꺾임=True) 시점 여부
      · True 일 때: 이전 고점 기록(최고수익률)을 종료 시점(현재가) 수익률로 재설정한 뒤,
        TREND_RIDING_EXIT_SELL_MODE에 따라 처리:
        - "TRAILING": 종료 시점 수익률을 새 고점으로 삼아 2단계 트레일링(1차 +1.0% 보존 / 2차 +1.2% 이상 고점 -0.2% 매도) 적용
        - "IMMEDIATE": 종료 시점 수익률이 +1.0% 이상인 차수는 즉시 익절 매도, 미만은 고점 초기화 후 홀딩
    - 한 폴링에서 여러 차수가 동시에 청산될 수 있음
    - 반환값: 매도 발생 시 True (이번 폴링에서 매수는 스킵)
    """
    if 현재가 <= 0:
        return False

    # [이상 틱 보류] ±SPIKE_TICK_PCT 초과 틱에서는 고점 갱신·매도 판정을 하지 않음
    if _이상틱_판정(Ticker, 현재가):
        if exit_riding:
            _보류된_라이딩종료[Ticker] = True  # 다음 정상 틱에서 라이딩 종료 처리 이어서 실행
        return False
    if _보류된_라이딩종료.pop(Ticker, False) and riding_mode is None:
        exit_riding = True

    file_name = trade_config[Ticker]["file_name"]
    df = 매매기록불러오기(file_name)

    미청산 = df[df["매도날짜"].isnull()]
    if 미청산.empty:
        return False

    하한가드_차단: List[str] = []
    청산된_차수_수 = 0
    총실현손익 = 0.0
    총수익률합 = 0.0
    청산된_포지션수 = 0
    title_symbol = Ticker.split('/')[0]
    매도발생 = False
    미저장_고점변경 = False
    보존단계_상향됨 = False

    누적_추적기 = 직전누적실현손익(df)

    for idx, row in 미청산.sort_values(by=["차수"], ascending=False).iterrows():
        차수 = int(row["차수"])
        매수가 = float(row["매수가"])
        매수수량 = float(row["매수수량"])
        매수금액 = float(row["매수금액"])
        config = trade_config[Ticker]["grid_config"].get(차수)
        if not config:
            continue
        if 매수가 <= 0:
            continue

        현재수익률 = (현재가 / 매수가 - 1.0) * 100.0
        try:
            raw_peak = row["최고수익률"] if "최고수익률" in row.index else None
            기존고점 = float(raw_peak) if raw_peak is not None and pd.notna(raw_peak) else 0.0
        except (TypeError, ValueError, KeyError):
            기존고점 = 0.0

        기존보존선, 기존보존태그 = 라이딩_보존매도선_계산(기존고점, TREND_RIDING_SELL_MODE)
        이전보존선, _ = 라이딩_보존매도선_계산(기존고점, riding_mode or TREND_RIDING_SELL_MODE)

        # 경계 틱 안전장치: 라이딩 중 +1.0%(TRAIL_STAGE1_PCT) 이상 도달했던 차수가
        # 1시간봉 5MA 이탈(exit_riding=True)과 동시에 동적 보존선(또는 +1.0%) 이하로 내려앉은 경우,
        # 고점 초기화로 인해 보존 매도가 누락되지 않도록 기존 고점의 보존선을 유지하고 즉시 보존 매도 트리거
        경계틱_보존매도 = (
            exit_riding
            and TREND_RIDING_SELL_MODE in ("PROFIT_RATIO", "STEP_LOCK", "STAGE1_ONLY", "ALL")
            and 기존고점 >= TRAIL_STAGE1_PCT
            and 기존보존선 > 0
            and 현재수익률 <= 기존보존선
        )

        if exit_riding and not 경계틱_보존매도:
            # 추세 라이딩 종료 시점: 이전(라이딩 전/중) 고점 기록을 무시하고 현재 시점 기준으로 재설정
            최고수익률 = max(0.0, 현재수익률)
            if round(최고수익률, 4) != round(기존고점, 4):
                df.at[idx, "최고수익률"] = round(최고수익률, 4)
                미저장_고점변경 = True
        else:
            최고수익률 = max(기존고점, 현재수익률)
            if 최고수익률 != 기존고점:
                df.at[idx, "최고수익률"] = round(최고수익률, 4)
                미저장_고점변경 = True
                if riding_mode in ("PROFIT_RATIO", "STEP_LOCK", "STAGE1_ONLY"):
                    신규보존선, _ = 라이딩_보존매도선_계산(최고수익률, riding_mode)
                    if round(신규보존선, 4) > round(이전보존선, 4):
                        보존단계_상향됨 = True

        매도조건 = False
        트레일매도선 = 0.0
        트레일단계 = 0
        라이딩_보존매도 = False  # 라이딩 중 이익 보존 매도 여부 플래그
        라이딩_보존태그 = ""     # 라이딩 보존 단계 라벨
        라이딩종료_즉시매도 = False  # 추세 라이딩 종료 시점 +1.0% 이상 즉시 매도 플래그
        if TRAILING_ENABLE:
            if 경계틱_보존매도:
                트레일단계 = 2 if 기존고점 >= TRAIL_STAGE2_PCT else 1
                트레일매도선 = 기존보존선
                매도조건 = True
                라이딩_보존매도 = True
                라이딩_보존태그 = 기존보존태그 or "1차-라이딩보존"
            elif exit_riding and TREND_RIDING_EXIT_SELL_MODE == "IMMEDIATE":
                # IMMEDIATE 모드: 추세 라이딩 종료 시점에 현재 수익률이 +1.0%(TRAIL_STAGE1_PCT) 이상이면 즉시 익절 매도
                if 현재수익률 >= TRAIL_STAGE1_PCT:
                    트레일단계 = 1
                    트레일매도선 = TRAIL_STAGE1_PCT
                    매도조건 = True
                    라이딩종료_즉시매도 = True
            elif riding_mode in ("PROFIT_RATIO", "STEP_LOCK", "STAGE1_ONLY"):
                if 최고수익률 >= TRAIL_STAGE1_PCT:
                    보존선, 보존태그 = 라이딩_보존매도선_계산(최고수익률, riding_mode)
                    트레일단계 = 2 if 최고수익률 >= TRAIL_STAGE2_PCT else 1
                    트레일매도선 = 보존선
                    매도조건 = (보존선 > 0 and 현재수익률 <= 보존선)
                    if 매도조건:
                        라이딩_보존매도 = True
                        라이딩_보존태그 = 보존태그 or "1차-라이딩보존"
            elif 최고수익률 >= TRAIL_STAGE2_PCT:
                # 2단계: 1.2% 이상 도달 후 다이내믹 트레일링 (고점 - 0.2%)
                트레일단계 = 2
                트레일매도선 = 최고수익률 - TRAIL_DISTANCE_PCT
                매도조건 = (현재수익률 <= 트레일매도선)
            elif 최고수익률 >= TRAIL_STAGE1_PCT:
                # 1단계: 1.0% 이상 도달 후 1차 이익 보존선 (1.0% 하회 시 매도)
                트레일단계 = 1
                트레일매도선 = TRAIL_STAGE1_PCT
                매도조건 = (현재수익률 <= 트레일매도선)
        else:
            목표가 = 매수가 * (1 + float(config["매도간격"]) / 100.0)
            매도조건 = 현재가 >= 목표가

        # [매도 하한 가드] 본전(+MIN_SELL_PROFIT_PCT) 미만에서는 보존/트레일링 매도 금지 → 보유 유지 (고점 기록은 유지)
        if 매도조건 and MIN_SELL_PROFIT_PCT > 0 and 현재수익률 < MIN_SELL_PROFIT_PCT:
            매도조건 = False
            하한가드_차단.append(f"{차수}차({현재수익률:+.2f}%)")

        if not 매도조건:
            continue

        if 더미행_여부(row):
            _원장_컬럼타입_정규화(df)
            df.at[idx, "최고수익률"] = round(최고수익률, 4)
            df.at[idx, "매도날짜"] = 지금()
            df.at[idx, "매도가"] = float(현재가)
            df.at[idx, "매도수량"] = 0.0
            df.at[idx, "매도금액"] = 0.0
            df.at[idx, "매도시현재가"] = float(현재가)
            df.at[idx, "매도슬리피지%"] = 0.0
            df.at[idx, "수수료"] = 0.0
            df.at[idx, "실현손익"] = 0.0
            df.at[idx, "수익률"] = 0.0
            df.at[idx, "누적실현손익"] = 누적_추적기
            df.at[idx, "청산유형"] = "더미청산"
            매매기록저장(df, file_name)
            미저장_고점변경 = False

            if TRAILING_ENABLE:
                if 라이딩종료_즉시매도:
                    단계_태그 = "라이딩종료-즉시익절"
                elif 라이딩_보존매도:
                    단계_태그 = 라이딩_보존태그 or "1차-라이딩보존"
                elif 트레일단계 > 0:
                    단계_태그 = f"{트레일단계}차"
                else:
                    단계_태그 = "트레일"
            else:
                단계_태그 = "고정목표"

            raw_btype = row["매수유형"] if "매수유형" in row.index else None
            orig_btype = 더미_원본유형(raw_btype)
            if DUMMY_SELL_ALERT_MODE != "OFF":
                더미매도_텔레그램알림(
                    Ticker, 차수, 매수가, 현재가, config,
                    buy_type=orig_btype, 단계_태그=단계_태그
                )
            봇_상태_동기화(Ticker, 현재가=현재가)
            print(
                f"✨ [더미 청산 완료] {Ticker} 차수 {차수} ({orig_btype}) [{단계_태그}] | "
                f"진입 {매수가:.{PRICE_LOG_DECIMALS}f} -> 청산 {현재가:.{PRICE_LOG_DECIMALS}f} "
                f"(참고수익률 {현재수익률:+.4f}%, 실현손익 0.0000)",
                flush=True
            )
            continue

        try:
            order_result = _그리드_매도주문(Ticker, 매수수량, 현재가, 매수가)
        except Exception as e:
            print(f"[매도 주문 실패] {e}")
            continue

        실제체결가, 실제체결수량, 실제체결금액 = 체결가_조회(
            Ticker, order_result, fallback_price=현재가, fallback_qty=매수수량
        )
        if 실제체결수량 <= 0:
            # 미체결(IOC 취소 등): 원장 기록 없이 보유 유지, 다음 폴링에서 재판정
            print(f"⏸️ [매도 미체결] {Ticker} 차수 {차수} → 원장 기록 없이 보유 유지", flush=True)
            continue
        df, 매수금액 = _부분체결_원장분할(df, idx, 실제체결수량)
        매도슬리피지 = 슬리피지_계산(현재가, 실제체결가)

        매도금액 = 실제체결금액
        수수료 = 매도금액 * float(trade_config[Ticker]["수수료율"])
        실현손익 = 매도금액 - 매수금액 - 수수료
        수익률 = (실현손익 / 매수금액) * 100.0 if 매수금액 else 0.0

        누적_추적기 += 실현손익
        현재누적손익 = 누적_추적기

        _원장_컬럼타입_정규화(df)
        df.at[idx, "최고수익률"] = round(최고수익률, 4)
        df.at[idx, "매도날짜"] = 지금()
        df.at[idx, "매도가"] = 실제체결가
        df.at[idx, "매도수량"] = 실제체결수량
        df.at[idx, "매도금액"] = 매도금액
        df.at[idx, "매도시현재가"] = 현재가
        df.at[idx, "매도슬리피지%"] = round(매도슬리피지, 4)
        df.at[idx, "수수료"] = 수수료
        df.at[idx, "실현손익"] = 실현손익
        df.at[idx, "수익률"] = 수익률
        df.at[idx, "누적실현손익"] = 현재누적손익
        df.at[idx, "청산유형"] = "그리드익절"
        매매기록저장(df, file_name)
        미저장_고점변경 = False

        if TRAILING_ENABLE:
            if 라이딩종료_즉시매도:
                단계_태그 = "라이딩종료-즉시익절"
            elif 라이딩_보존매도:
                단계_태그 = 라이딩_보존태그 or "1차-라이딩보존"
            elif 트레일단계 > 0:
                단계_태그 = f"{트레일단계}차"
            else:
                단계_태그 = "트레일"
            트레일라인 = (
                f"📍 *트레일링({단계_태그})*: 고점`{최고수익률:.4f}%` / "
                f"매도선`{트레일매도선:.4f}%` / 청산시`{현재수익률:.4f}%`\n"
            )
        else:
            단계_태그 = "고정목표"
            트레일라인 = (
                f"🎯 *고정 목표가*: `{매수가 * (1 + float(config['매도간격']) / 100.0):.6f} USDT`\n"
            )

        손익블록 = ""
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                손익블록 = 총수익_텔레그램라인(Ticker, 현재가)
            except Exception as e:
                print(f"[매도 텔레그램 - 총수익 추가 실패] {e}")

        보유금라인 = 보유금_텔레그램라인(Ticker, df)
        당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)

        message = (
            f"🌟[{title_symbol}_그리드롱 청산 완료]🌟\n"
            f"━━━━━━━━━━━━━━━\n"
            f"📊 *종목*: `{Ticker}`\n"
            f"🔢 *차수*: `{차수}`\n"
            f"💵 *시장가*: `{현재가:.6f} USDT`\n"
            f"🎯 *실제 체결가*: `{실제체결가:.6f} USDT`\n"
            f"📐 *슬리피지*: `{매도슬리피지:+.4f}%`\n"
            f"📦 *체결수량*: `{실제체결수량}`\n"
            f"💰 *매도금액*: `{매도금액:.6f} USDT`\n"
            f"{트레일라인}"
            f"✨ *【 실현 손익 】*: *`{실현손익:+.4f} USDT`* (`{수익률:+.4f}%`)\n"
            f"{손익블록}"
            f"{보유금라인}"
            f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"{당일손익라인}"
            f"━━━━━━━━━━━━━━━"
        )

        telegram_alert.SendMessage(message)

        # [구글 시트 체결 기록 전송 추가] (대시보드 실시간 일치화 메트릭 동봉)
        미실현_val, _, _, _, 사이클_val = 0.0, 0.0, 0.0, 0.0, 0.0
        회차_val = 1
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                미실현_val, _, _, _, 사이클_val = 총수익_계산(Ticker, 현재가)
                회차_val = 총수익_사이클회차_조회(Ticker)
            except Exception as e:
                print(f"[매도 시트전송 - 총수익 계산 실패] {e}")

        sheet_logger.log_trade(
            action="SELL",
            symbol=Ticker,
            level=f"{차수}차",
            price=실제체결가,
            amount=실제체결수량,
            fee=수수료,
            pnl=실현손익,
            pnl_pct=수익률,
            note=f"{단계_태그} 익절 완료 (고점 {최고수익률:+.2f}%, 기준 {트레일매도선:+.2f}%) | 미실현:{미실현_val:+.4f} | 사이클:{사이클_val:+.4f} ({회차_val}회차)"
        )
        if OFFSET_RESCUE_ENABLE and 실현손익 > 0:
            try:
                구제적립금_적립(Ticker, 실현손익, 현재가, df=df, source_label=f"{차수}차 그리드익절")
            except Exception as e:
                print(f"⚠️ [구제적립금 적립 오류] {e}", flush=True)
        봇_상태_동기화(Ticker, 현재가=현재가)  # 보유 차수 스냅샷(open_lots) 갱신

        print(
            f"💸 매도 완료 - {Ticker} 차수 {차수} [{단계_태그}] | "
            f"체결가 {실제체결가:.{PRICE_LOG_DECIMALS}f} "
            f"(시장가 {현재가:.{PRICE_LOG_DECIMALS}f}, 슬리피지 {매도슬리피지:+.4f}%) | "
            f"손익 {실현손익:+.4f} USDT | "
            f"수익률 {수익률:+.4f}% | "
            f"고점 {최고수익률:+.4f}% | "
            f"기준 {트레일매도선:+.4f}% | "
            f"누적 {현재누적손익:+.4f}",
            flush=True
        )

        청산된_차수_수 += 1
        총실현손익 += 실현손익
        총수익률합 += 수익률
        청산된_포지션수 += 1
        매도발생 = True

        # [보완 3] 쿨링 전 상위 차수(매수가 >= P_prev) 익절 매도 체결 시 잔여 공백 예약 즉시 클리어 및 미매도 점검
        try:
            st = 공백복원_상태로드(Ticker)
            st_orders = st.get("orders", [])
            st_prev = float(st.get("prev_price", 0.0))
            if st_orders and st_prev > 0 and 매수가 >= (st_prev * 0.999):
                cleared_n = len(st_orders)
                사유 = f"쿨링 전 상위 {차수}차수(매수가 {매수가:.4f} USDT) 익절 매도 ➔ 잔여 예약 {cleared_n}개 자동 클리어"
                공백복원_종료_미매도차수_점검(Ticker, 사유=사유, 현재가=현재가)
        except Exception as e:
            print(f"⚠️ [공백 복원 매도 연동 오류] {e}", flush=True)

    if 하한가드_차단:
        guard_msg = (
            f"🛡️ [매도 하한 가드] {Ticker} {len(하한가드_차단)}개 차수 보유 유지 "
            f"(현재가 {현재가:.{PRICE_LOG_DECIMALS}f}, 하한 +{MIN_SELL_PROFIT_PCT}%): {', '.join(하한가드_차단)}"
        )
        # 차단 차수 구성이 바뀔 때만 텔레그램 1회, 콘솔은 10분 간격 (장기 보유 시 스팸 방지)
        guard_key = ",".join(s.split("(")[0] for s in 하한가드_차단)
        구성변경 = _last_floor_guard_set.get(Ticker) != guard_key
        if 구성변경 or time.time() - _last_floor_guard_alert.get(Ticker, 0.0) >= 600.0:
            _last_floor_guard_alert[Ticker] = time.time()
            print(guard_msg, flush=True)
        if 구성변경:
            _last_floor_guard_set[Ticker] = guard_key
            try:
                telegram_alert.SendMessage(guard_msg)
            except Exception:
                pass
    else:
        _last_floor_guard_set.pop(Ticker, None)

    if 미저장_고점변경:
        매매기록저장(df, file_name)
        if riding_mode and (보존단계_상향됨 or (time.time() - _last_riding_peak_sync.get(Ticker, 0.0) >= 15.0)):
            _last_riding_peak_sync[Ticker] = time.time()
            봇_상태_동기화(Ticker)

    if 청산된_포지션수 >= 2:
        평균수익률 = 총수익률합 / 청산된_포지션수
        print(
            f"📋 [{Ticker}] 다중 청산 요약 - "
            f"{청산된_차수_수}개 차수 | "
            f"총손익 {총실현손익:+.4f} USDT | "
            f"평균수익률 {평균수익률:+.4f}%",
            flush=True
        )

    return 매도발생


# =========================================================
# 🛟 D 전략 핵심 엔진: 구제 대상 조회 & 하이브리드(부분+전량) 상계 소각
# =========================================================

def 구제대상_목록조회(
    Ticker: str,
    df: Optional[pd.DataFrame],
    현재가: float,
) -> List[Dict[str, Any]]:
    """
    엑셀 미청산 실제 차수 중 손실 괴리율 <= OFFSET_TARGET_LOSS_PCT(-50.0%) 인 타겟 조회.
    (더미 기록은 절대 포함하지 않으며, 시간·칸 이격 조건 없이 수익률 단독 기준으로 선정)
    우선순위: 매수가 내림차순(최상단 1차 우선) → 매수날짜 오름차순 → 차수 오름차순
    """
    if (not OFFSET_RESCUE_ENABLE) or float(현재가 or 0.0) <= 0.0:
        return []
    try:
        if df is None:
            file_name = trade_config[Ticker]["file_name"]
            df = 매매기록불러오기(file_name)
        if df is None or df.empty:
            return []
        open_df = df[df["매도날짜"].isnull() & 실매수_마스크(df)]
        if open_df.empty:
            return []

        px = float(현재가)
        threshold = float(OFFSET_TARGET_LOSS_PCT) + 1e-9
        targets: List[Dict[str, Any]] = []
        for idx, row in open_df.iterrows():
            try:
                buy_price = float(row["매수가"])
                qty = float(row["매수수량"])
                cost = float(row["매수금액"])
                level = int(row["차수"])
            except Exception:
                continue
            if buy_price <= 0 or qty <= 0:
                continue
            loss_pct = ((px / buy_price) - 1.0) * 100.0
            if loss_pct <= threshold:
                buy_dt = pd.to_datetime(row.get("매수날짜"), errors="coerce")
                buy_dt_sort = buy_dt.to_pydatetime() if pd.notna(buy_dt) else datetime.max
                targets.append({
                    "idx": idx,
                    "level": level,
                    "buy_price": buy_price,
                    "qty": qty,
                    "cost": cost,
                    "loss_pct": loss_pct,
                    "buy_dt_sort": buy_dt_sort,
                })

        targets.sort(key=lambda t: (-t["buy_price"], t["buy_dt_sort"], t["level"]))
        return targets
    except Exception as e:
        print(f"⚠️ [구제대상 조회 오류] {Ticker}: {e}", flush=True)
        return []


def _구제상계_실행계획_계산(
    Ticker: str,
    target: Dict[str, Any],
    현재가: float,
    pool_usdt: float,
    has_pending_gap: bool,
) -> Dict[str, Any]:
    """
    3-B(HYBRID_PARTIAL) / 3-A(FULL_ONLY) 실행 계획 산출.
    - 전량 가능(Q_raw >= Q_rem): 공백 대기 시 시프트 충돌 방지를 위해 전량 보류(가능하면 안전 부분 폴백)
    - 부분 가능(Q_raw < Q_rem): 내림 정밀도 + 10 USDT 최소주문 + 6 USDT 잔여 더스트 자동 축소 방어
    """
    px = float(현재가)
    B = float(target["buy_price"])
    Q_rem = float(target["qty"])
    f = float(trade_config[Ticker]["수수료율"])

    loss_per_unit = B - px * (1.0 - f)
    if loss_per_unit <= 0.0:
        return {"action": "SKIP", "reason": "PROFIT_ABOVE_COST", "loss_per_unit": loss_per_unit}
    if pool_usdt <= 0.0:
        return {"action": "WAIT", "reason": "EMPTY_POOL", "loss_per_unit": loss_per_unit}

    Q_raw = pool_usdt / loss_per_unit
    trim_mode = str(OFFSET_TRIM_MODE or "HYBRID_PARTIAL").upper().strip()
    min_partial_usdt = float(MIN_OFFSET_ORDER_USDT)
    min_dust_usdt = float(MIN_REMAINING_DUST_USDT)
    min_full_usdt = float(MIN_OFFSET_FULL_ORDER_USDT)

    # ── 경로 A: 현재 적립금으로 타겟 잔량 100% 완판 가능 ──
    if Q_raw >= Q_rem - 1e-12:
        if OFFSET_PAUSE_WHEN_GAP_PENDING and has_pending_gap:
            if trim_mode == "HYBRID_PARTIAL":
                max_safe_qty, min_qty = _거래소_수량_내림(Ticker, Q_rem - (min_dust_usdt / px) + 1e-12)
                rem_safe = round(max(0.0, Q_rem - max_safe_qty), 8)
                if (
                    max_safe_qty >= min_qty
                    and rem_safe > 1e-8
                    and (max_safe_qty * px) >= min_partial_usdt
                    and (rem_safe * px) >= (min_dust_usdt - 1e-6)
                ):
                    return {
                        "action": "PARTIAL",
                        "qty": max_safe_qty,
                        "loss_per_unit": loss_per_unit,
                        "reason": "GAP_PENDING_PARTIAL_FALLBACK",
                    }
            return {"action": "WAIT", "reason": "GAP_FULL_DEFERRED", "loss_per_unit": loss_per_unit}

        _, min_qty = _거래소_수량_내림(Ticker, Q_rem)
        if Q_rem < min_qty or (Q_rem * px) < min_full_usdt:
            return {"action": "WAIT", "reason": "BELOW_MIN_FULL_ORDER", "loss_per_unit": loss_per_unit}
        return {"action": "FULL", "qty": Q_rem, "loss_per_unit": loss_per_unit, "reason": "FULL_AFFORDABLE"}

    # ── 경로 B: 부분 상계 ──
    if trim_mode == "FULL_ONLY":
        return {"action": "WAIT", "reason": "FULL_ONLY_WAIT", "loss_per_unit": loss_per_unit}

    Q_part, min_qty = _거래소_수량_내림(Ticker, Q_raw)
    if Q_part <= 0.0 or Q_part < min_qty or (Q_part * px) < min_partial_usdt:
        return {"action": "WAIT", "reason": "BELOW_MIN_PARTIAL_ORDER", "loss_per_unit": loss_per_unit}

    rem_after = round(max(0.0, Q_rem - Q_part), 8)
    if rem_after <= 1e-8:
        if OFFSET_PAUSE_WHEN_GAP_PENDING and has_pending_gap:
            return {"action": "WAIT", "reason": "GAP_FULL_DEFERRED", "loss_per_unit": loss_per_unit}
        if (Q_rem * px) < min_full_usdt:
            return {"action": "WAIT", "reason": "BELOW_MIN_FULL_ORDER", "loss_per_unit": loss_per_unit}
        return {"action": "FULL", "qty": Q_rem, "loss_per_unit": loss_per_unit, "reason": "FULL_AFFORDABLE"}

    # 잔여 더스트 방어: (Q_rem - Q_part) * 현재가 < MIN_REMAINING_DUST_USDT 이면 수량 축소 재검증
    if (rem_after * px) < (min_dust_usdt - 1e-6):
        Q_adj, _ = _거래소_수량_내림(Ticker, Q_rem - (min_dust_usdt / px) + 1e-12)
        rem_adj = round(max(0.0, Q_rem - Q_adj), 8)
        if (
            Q_adj >= min_qty
            and rem_adj > 1e-8
            and (Q_adj * px) >= min_partial_usdt
            and (rem_adj * px) >= (min_dust_usdt - 1e-6)
        ):
            Q_part = Q_adj
        else:
            return {"action": "WAIT", "reason": "DUST_GUARD_WAIT_FULL", "loss_per_unit": loss_per_unit}

    return {"action": "PARTIAL", "qty": Q_part, "loss_per_unit": loss_per_unit, "reason": "PARTIAL_OK"}


def 구제상계_청산실행(Ticker: str, 현재가: float, 라이딩_중: bool = False) -> bool:
    """
    D 전략(구제 적립금 상계 청산) 메인 실행 함수.
    - 추세 라이딩 중(5-A)에는 소각을 보류하고 적립금만 보존합니다.
    - 부분 상계(PARTIAL)는 원장 행 분할(청산유형="구제부분상계")로 기록해 총수익/수량을 즉시 일치시킵니다.
    - 전량 완판(FULL)은 청산유형="구제상계청산" 마감 후 잔여 차수를 1~(N-1)차로 상단 시프트합니다.
    """
    if (not OFFSET_RESCUE_ENABLE) or float(현재가 or 0.0) <= 0.0:
        return False
    if 총수익청산락_여부(Ticker):
        return False
    if OFFSET_PAUSE_IN_TREND_RIDING and 라이딩_중:
        if OFFSET_RESET_POOL_WHEN_NO_TARGET:
            구제적립금_대상없음_자동초기화(Ticker, 현재가, reason="추세라이딩 중 구제대상 0개")
        return False

    st_init = 구제적립금_상태로드(Ticker)
    if float(st_init.get("offset_pool_usdt", 0.0)) <= 0.0:
        return False

    file_name = trade_config[Ticker]["file_name"]
    수수료율 = float(trade_config[Ticker]["수수료율"])
    title_symbol = Ticker.split("/")[0]
    trimmed_any = False

    for _ in range(max(1, int(OFFSET_MAX_TRIMS_PER_POLL))):
        df = 매매기록불러오기(file_name)
        targets = 구제대상_목록조회(Ticker, df, 현재가)
        if not targets:
            if OFFSET_RESET_POOL_WHEN_NO_TARGET:
                구제적립금_대상없음_자동초기화(Ticker, 현재가, df=df, reason="구제대상 0개")
            break

        st = 구제적립금_상태로드(Ticker)
        pool_usdt = float(st.get("offset_pool_usdt", 0.0))
        if pool_usdt <= 0.0:
            break

        has_pending_gap, _, _, _ = 공백복원_예약차수_조회(Ticker)
        target = targets[0]
        plan = _구제상계_실행계획_계산(Ticker, target, 현재가, pool_usdt, has_pending_gap)
        if plan.get("action") not in ("FULL", "PARTIAL"):
            break

        idx = target["idx"]
        if idx not in df.index or pd.notna(df.at[idx, "매도날짜"]):
            break

        row = df.loc[idx]
        차수 = int(row["차수"])
        매수가 = float(row["매수가"])
        orig_qty = float(row["매수수량"])
        orig_cost = float(row["매수금액"])
        req_qty = float(plan["qty"])

        if plan["action"] == "FULL" or req_qty >= orig_qty - 1e-8:
            엑셀_스냅샷_백업(Ticker, file_name)

        try:
            order_result = bitgetX.create_market_sell_order(
                symbol=Ticker, amount=req_qty, params={"reduceOnly": True}
            )
        except Exception as e:
            print(f"⚠️ [구제상계 매도 실패 - {Ticker} {차수}차] {e}", flush=True)
            break

        실제체결가, 실제체결수량, 실제체결금액 = 체결가_조회(
            Ticker, order_result, fallback_price=현재가, fallback_qty=req_qty
        )
        if 실제체결수량 <= 0:
            break

        매도슬리피지 = 슬리피지_계산(현재가, 실제체결가)
        매도금액 = float(실제체결금액)
        수수료 = 매도금액 * 수수료율
        rem_qty = round(max(0.0, orig_qty - 실제체결수량), 8)
        is_effective_full = (plan["action"] == "FULL") or (rem_qty <= 1e-8)
        now_dt = 지금().replace(microsecond=0)

        if is_effective_full:
            if plan["action"] != "FULL":
                엑셀_스냅샷_백업(Ticker, file_name)

            실현손익 = 매도금액 - orig_cost - 수수료
            수익률 = (실현손익 / orig_cost) * 100.0 if orig_cost else 0.0
            actual_loss = max(0.0, -실현손익)

            # 신규 원장(미청산 행만 존재하는 상태)에서 pandas 2.x/3.x dtype 충돌 방지
            for _str_col in ("청산유형", "매수유형"):
                if _str_col in df.columns and df[_str_col].dtype != object:
                    df[_str_col] = df[_str_col].astype(object)
            for _num_col in ("매도가", "매도수량", "매도금액", "매도시현재가", "매도슬리피지%", "수수료", "실현손익", "수익률", "누적실현손익"):
                if _num_col in df.columns:
                    df[_num_col] = pd.to_numeric(df[_num_col], errors="coerce").astype(float)

            df.at[idx, "매도날짜"] = now_dt
            df.at[idx, "매도가"] = 실제체결가
            df.at[idx, "매도수량"] = 실제체결수량
            df.at[idx, "매도금액"] = 매도금액
            df.at[idx, "매도시현재가"] = 현재가
            df.at[idx, "매도슬리피지%"] = round(매도슬리피지, 4)
            df.at[idx, "수수료"] = 수수료
            df.at[idx, "실현손익"] = 실현손익
            df.at[idx, "수익률"] = 수익률
            df.at[idx, "청산유형"] = "구제상계청산"

            # 상단 하향 시프트(Top-Down Re-indexing): 실매수 0개 시 잔여 더미 일괄 마감, 아니면 전체 재정렬
            rem_real_cnt = int((df["매도날짜"].isnull() & 실매수_마스크(df)).sum())
            if rem_real_cnt == 0:
                _더미_미청산_일괄마감(
                    df, 현재가, 직전누적실현손익(df) + 실현손익, 청산유형="더미전체청산"
                )
                reindexed_count = 0
            else:
                rem_open = df[df["매도날짜"].isnull()].copy()
                reindexed_count = len(rem_open)
                if reindexed_count > 0:
                    rem_sorted = rem_open.sort_values(
                        by=["매수가", "매수날짜", "차수"],
                        ascending=[False, True, True],
                        kind="stable",
                    )
                    for new_lvl, r_idx in enumerate(rem_sorted.index, start=1):
                        df.loc[r_idx, "차수"] = new_lvl

            매매기록저장(df, file_name)

            reentry_until = (
                time.time() + float(OFFSET_EMPTY_REENTRY_COOLDOWN_SEC)
                if (reindexed_count == 0 and float(OFFSET_EMPTY_REENTRY_COOLDOWN_SEC or 0) > 0)
                else None
            )
            new_st = 구제적립금_차감(Ticker, actual_loss, is_full=True, empty_reentry_until=reentry_until)
            if OFFSET_RESET_POOL_WHEN_NO_TARGET and float(new_st.get("offset_pool_usdt", 0.0)) > 0.0:
                _reset_after_full, _ = 구제적립금_대상없음_자동초기화(
                    Ticker,
                    현재가,
                    df=df,
                    reason="전량 상계 완판 후 구제대상 0개",
                    send_telegram=False,
                    sync=False,
                )
                if _reset_after_full:
                    new_st = 구제적립금_상태로드(Ticker)
            shift_desc = f"1~{reindexed_count}차 시프트 완료" if reindexed_count > 0 else "전량 소각 완료 (보유 0개)"

            if sheet_logger is not None:
                sheet_logger.log_trade(
                    action="SELL",
                    symbol=Ticker,
                    level=f"{차수}차",
                    price=실제체결가,
                    amount=실제체결수량,
                    fee=수수료,
                    pnl=실현손익,
                    pnl_pct=수익률,
                    event="OFFSET_TRIM_FULL",
                    is_dummy=False,
                    close_all=True,
                    note=f"구제 적립금 전량 상계 청산 ({shift_desc}) | 상계차감:{actual_loss:.4f} | 잔여풀:{new_st['offset_pool_usdt']:.4f}",
                )
            봇_상태_동기화(Ticker, 현재가=현재가)

            보유금라인 = 보유금_텔레그램라인(Ticker, df)
            당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)
            try:
                telegram_alert.SendMessage(
                    f"🛟 *[{title_symbol}_구제 적립금 전량 상계 청산 완료]*\n"
                    f"━━━━━━━━━━━━━━━\n"
                    f"📊 *종목*: `{Ticker}`\n"
                    f"🔢 *완판 차수*: `{차수}차` (원금 `{orig_cost:.4f} USDT`)\n"
                    f"💵 *매수가 → 체결가*: `{매수가:.6f}` → `{실제체결가:.6f} USDT` (`{매도슬리피지:+.4f}%`)\n"
                    f"📦 *소각 수량*: `{실제체결수량:g}` (`{매도금액:.4f} USDT` 회수)\n"
                    f"⚖️ *확정 손익(상계 차감)*: `{실현손익:+.4f} USDT` (`-{actual_loss:.4f} USDT`)\n"
                    f"🏦 *잔여 구제 적립금*: `{new_st['offset_pool_usdt']:,.4f} USDT`\n"
                    f"🔄 *상단 시프트*: `{shift_desc}`\n"
                    f"{보유금라인}"
                    f"🕒 *시간*: `{now_dt.strftime('%Y-%m-%d %H:%M:%S')}`\n"
                    f"{당일손익라인}"
                    f"━━━━━━━━━━━━━━━"
                )
            except Exception as e:
                print(f"[구제전량상계 텔레그램 알림 실패] {e}", flush=True)

            print(
                f"🛟 [구제 전량상계] {Ticker} {차수}차 | {매수가:.4f}→{실제체결가:.4f} | "
                f"수량 {실제체결수량:g} | 손실 -{actual_loss:.4f} | 잔여풀 {new_st['offset_pool_usdt']:.4f} | {shift_desc}",
                flush=True,
            )
            trimmed_any = True
        else:
            # ── 부분 상계: 원장 행 분할 (Row Split) ──
            sold_ratio = min(1.0, 실제체결수량 / orig_qty) if orig_qty > 0 else 1.0
            sold_cost = orig_cost * sold_ratio
            rem_cost = max(0.0, orig_cost - sold_cost)
            실현손익 = 매도금액 - sold_cost - 수수료
            수익률 = (실현손익 / sold_cost) * 100.0 if sold_cost else 0.0
            actual_loss = max(0.0, -실현손익)

            # 1) 기존 미청산 원본 행의 잔여 수량·원금 갱신 (차수·매수날짜·매수가 유지)
            df.at[idx, "매수수량"] = rem_qty
            df.at[idx, "매수금액"] = rem_cost

            # 2) 소각 체결분 독립 청산 행 추가
            split_row = {
                "종목": Ticker,
                "차수": 차수,
                "매수날짜": row["매수날짜"],
                "매수가": 매수가,
                "매수수량": 실제체결수량,
                "매수금액": sold_cost,
                "매수시현재가": row["매수시현재가"] if "매수시현재가" in row.index else 매수가,
                "매수슬리피지%": row["매수슬리피지%"] if "매수슬리피지%" in row.index else 0.0,
                "최고수익률": row["최고수익률"] if "최고수익률" in row.index else 0.0,
                "매도날짜": now_dt,
                "매도가": 실제체결가,
                "매도수량": 실제체결수량,
                "매도금액": 매도금액,
                "매도시현재가": 현재가,
                "매도슬리피지%": round(매도슬리피지, 4),
                "수수료": 수수료,
                "실현손익": 실현손익,
                "수익률": 수익률,
                "누적실현손익": 0.0,  # 매매기록저장()에서 매도날짜 순으로 자동 재계산
                "청산유형": "구제부분상계",
                "매수유형": row["매수유형"] if "매수유형" in row.index and pd.notna(row["매수유형"]) else "일반매수",
            }
            split_df = pd.DataFrame([split_row]).reindex(columns=df.columns)
            df = pd.concat([df, split_df], ignore_index=True)

            매매기록저장(df, file_name)
            new_st = 구제적립금_차감(Ticker, actual_loss, is_full=False)
            rem_eval = rem_qty * 실제체결가

            if sheet_logger is not None:
                sheet_logger.log_trade(
                    action="SELL",
                    symbol=Ticker,
                    level=f"{차수}차",
                    price=실제체결가,
                    amount=실제체결수량,
                    fee=수수료,
                    pnl=실현손익,
                    pnl_pct=수익률,
                    event="OFFSET_TRIM_PARTIAL",
                    is_dummy=False,
                    close_all=False,
                    note=f"구제 적립금 부분 상계 (잔여 {rem_qty:g}개 / {rem_eval:.2f} USDT) | 상계차감:{actual_loss:.4f} | 잔여풀:{new_st['offset_pool_usdt']:.4f}",
                )
            봇_상태_동기화(Ticker, 현재가=현재가)

            보유금라인 = 보유금_텔레그램라인(Ticker, df)
            당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)
            try:
                telegram_alert.SendMessage(
                    f"🛟 *[{title_symbol}_구제 적립금 부분 상계 완료]*\n"
                    f"━━━━━━━━━━━━━━━\n"
                    f"📊 *종목*: `{Ticker}`\n"
                    f"🔢 *대상 차수*: `{차수}차` (원장 행 분할 기록)\n"
                    f"💵 *매수가 → 체결가*: `{매수가:.6f}` → `{실제체결가:.6f} USDT` (`{매도슬리피지:+.4f}%`)\n"
                    f"✂️ *이번 소각*: `{실제체결수량:g}` (`{매도금액:.4f} USDT` 현금 회수)\n"
                    f"📦 *차수 잔여*: `{orig_qty:g}` → `{rem_qty:g}` (잔여 평가 `{rem_eval:.2f} USDT`)\n"
                    f"⚖️ *확정 손익(상계 차감)*: `{실현손익:+.4f} USDT` (`-{actual_loss:.4f} USDT`)\n"
                    f"🏦 *잔여 구제 적립금*: `{new_st['offset_pool_usdt']:,.4f} USDT`\n"
                    f"{보유금라인}"
                    f"🕒 *시간*: `{now_dt.strftime('%Y-%m-%d %H:%M:%S')}`\n"
                    f"{당일손익라인}"
                    f"━━━━━━━━━━━━━━━"
                )
            except Exception as e:
                print(f"[구제부분상계 텔레그램 알림 실패] {e}", flush=True)

            print(
                f"🛟 [구제 부분상계] {Ticker} {차수}차 | {매수가:.4f}→{실제체결가:.4f} | "
                f"소각 {실제체결수량:g} (잔여 {rem_qty:g}) | 손실 -{actual_loss:.4f} | 잔여풀 {new_st['offset_pool_usdt']:.4f}",
                flush=True,
            )
            trimmed_any = True

    return trimmed_any


def _manual_sell_file_path(Ticker: str) -> str:
    safe = Ticker.replace("/", "_").replace(":", "_")
    base_dir = "/var/autobot/bitget_grid" if os.path.exists("/var/autobot/bitget_grid") else "."
    return os.path.join(base_dir, f".{safe}_manual_sell.json")


def _drain_manual_commands_for_ticker(Ticker: str) -> List[Dict[str, Any]]:
    """원격 시트 명령 큐와 로컬 JSON 파일 트리거에서 현재 종목용 수동 명령을 수집."""
    if sheet_logger is not None:
        try:
            for cmd in sheet_logger.pop_commands():
                if not isinstance(cmd, dict):
                    continue
                cmd_sym = str(cmd.get("symbol") or "").strip()
                target_t = cmd_sym if cmd_sym in trade_config else (Ticker if not cmd_sym or len(종목코드목록) == 1 else "")
                if target_t:
                    _pending_manual_cmds_by_ticker.setdefault(target_t, []).append(cmd)
                else:
                    cid = str(cmd.get("cmd_id") or "")
                    if cid:
                        sheet_logger.ack_command(cid, "REJECTED", f"요청 종목({cmd_sym})을 이 봇에서 찾을 수 없습니다.")
        except Exception as e:
            print(f"[수동 매도 큐 조회 오류] {e}")

    cmds = _pending_manual_cmds_by_ticker.pop(Ticker, [])

    local_path = _manual_sell_file_path(Ticker)
    if os.path.exists(local_path):
        try:
            with open(local_path, "r", encoding="utf-8") as f:
                raw_local = json.load(f)
            os.remove(local_path)
            if isinstance(raw_local, list):
                cmds.extend([x for x in raw_local if isinstance(x, dict)])
            elif isinstance(raw_local, dict):
                cmds.append(raw_local)
        except Exception as e:
            print(f"[로컬 수동 매도 파일 처리 오류] {e}")
            try:
                os.remove(local_path)
            except Exception:
                pass

    return cmds


def _ack_manual_cmd(cmd_id: str, status: str, message: str, result: Optional[Dict[str, Any]] = None) -> None:
    if sheet_logger is not None and cmd_id and not cmd_id.startswith("local-"):
        sheet_logger.ack_command(cmd_id, status, message, result=result)


def 라이딩_수동매도_처리(Ticker: str, 현재가: float, 라이딩_중: bool) -> bool:
    """
    대시보드(또는 로컬 트리거)에서 요청한 '추세 라이딩 홀딩 차수 수동 익절' 명령을
    main_loop 단일 스레드 컨텍스트에서 4중 안전 검증 후 실행합니다.

    4중 안전 가드:
      1) 명령 유효기간(TTL 60초) 이내인지 확인
      2) 현재 추세 라이딩 상태(라이딩_중 == True)인지 확인
      3) 요청 차수가 엑셀 원장상 미청산(매도날짜 없음) 보유 중인지 확인 (중복 cmd_id 차단 포함)
      4) 체결 직전 평가 수익률이 +TRAIL_STAGE1_PCT(+1.0%) 이상인지 확인
    """
    if 현재가 <= 0:
        return False

    cmds = _drain_manual_commands_for_ticker(Ticker)
    if not cmds:
        return False

    file_name = trade_config[Ticker]["file_name"]
    title_symbol = Ticker.split('/')[0]
    수수료율 = float(trade_config[Ticker]["수수료율"])
    수동매도발생 = False
    now_sec = time.time()

    if len(_processed_manual_cmd_ids) > 200:
        cutoff = now_sec - 600.0
        for k in [k for k, ts in _processed_manual_cmd_ids.items() if ts < cutoff]:
            _processed_manual_cmd_ids.pop(k, None)

    for cmd in cmds:
        cmd_id = str(cmd.get("cmd_id") or f"local-{int(now_sec * 1000)}").strip()
        if cmd_id in _processed_manual_cmd_ids:
            continue
        _processed_manual_cmd_ids[cmd_id] = now_sec

        action_name = str(cmd.get("action") or "MANUAL_SELL_RIDING").upper().strip()
        if action_name not in ("MANUAL_SELL_RIDING", "MANUAL_SELL"):
            continue

        # ── 가드 1: 명령 TTL(60초) 초과 검사 ──
        now_ms = int(time.time() * 1000)
        exp_ms = int(cmd.get("expires_at_ms") or 0)
        crt_ms = int(cmd.get("created_at_ms") or 0)
        if (exp_ms > 0 and now_ms > exp_ms) or (exp_ms <= 0 and crt_ms > 0 and (now_ms - crt_ms) > 60000):
            err_msg = "수동 매도 요청 유효시간(60초)이 만료되어 자동 취소되었습니다."
            print(f"⏱️ [수동매도 만료] {Ticker} | {cmd_id} | {err_msg}", flush=True)
            _ack_manual_cmd(cmd_id, "EXPIRED", err_msg)
            continue

        # ── 가드 2: 추세 라이딩 활성 상태 검사 ──
        if not 라이딩_중:
            err_msg = "현재 추세 라이딩(1시간봉 5MA 상승 홀딩) 상태가 아니므로 수동 매도가 거부되었습니다."
            print(f"🛡️ [수동매도 거부] {Ticker} | {cmd_id} | {err_msg}", flush=True)
            _ack_manual_cmd(cmd_id, "REJECTED", err_msg)
            continue

        df = 매매기록불러오기(file_name)
        미청산 = df[df["매도날짜"].isnull() & 실매수_마스크(df)]
        if 미청산.empty:
            err_msg = "현재 미청산 보유 중인 차수가 없습니다."
            _ack_manual_cmd(cmd_id, "REJECTED", err_msg)
            continue

        # ── 가드 3 & 4: 대상 차수 & +1.0% 이상 수익 중인지 검사 ──
        scope = str(cmd.get("scope") or "").upper().strip()
        raw_levels = cmd.get("levels")
        is_all_riding = (scope == "ALL_RIDING") or (str(raw_levels).upper() == "ALL_RIDING")

        eligible_rows: List[Tuple[Any, Any, float, float]] = []
        if is_all_riding:
            for idx, row in 미청산.sort_values(by=["차수"], ascending=False).iterrows():
                매수가 = float(row["매수가"])
                if 매수가 <= 0:
                    continue
                현재수익률 = (현재가 / 매수가 - 1.0) * 100.0
                if 현재수익률 >= float(TRAIL_STAGE1_PCT):
                    eligible_rows.append((idx, row, 매수가, 현재수익률))
            if not eligible_rows:
                err_msg = f"현재 수익률 +{TRAIL_STAGE1_PCT}% 이상인 라이딩 홀딩 차수가 없습니다."
                _ack_manual_cmd(cmd_id, "REJECTED", err_msg)
                continue
        else:
            lvl_list = raw_levels if isinstance(raw_levels, list) else [raw_levels]
            req_set = set()
            for x in lvl_list:
                try:
                    n = int(str(x).replace("차", "").strip())
                    if n > 0:
                        req_set.add(n)
                except (TypeError, ValueError):
                    pass
            if not req_set:
                _ack_manual_cmd(cmd_id, "REJECTED", "유효한 차수 번호가 전달되지 않았습니다.")
                continue

            level_ints = pd.to_numeric(미청산["차수"], errors="coerce").fillna(-1).astype(int)
            matched = 미청산[level_ints.isin(req_set)].sort_values(by=["차수"], ascending=False)
            if matched.empty:
                err_msg = f"요청 차수({sorted(req_set)})는 이미 청산되었거나 보유 중이 아닙니다."
                _ack_manual_cmd(cmd_id, "REJECTED", err_msg)
                continue

            below_levels = []
            for idx, row in matched.iterrows():
                차수 = int(row["차수"])
                매수가 = float(row["매수가"])
                if 매수가 <= 0:
                    continue
                현재수익률 = (현재가 / 매수가 - 1.0) * 100.0
                if 현재수익률 >= float(TRAIL_STAGE1_PCT):
                    eligible_rows.append((idx, row, 매수가, 현재수익률))
                else:
                    below_levels.append((차수, 현재수익률))

            if not eligible_rows:
                detail_txt = ", ".join(f"{lv}차({r:+.2f}%)" for lv, r in below_levels)
                err_msg = f"현재 수익률이 +{TRAIL_STAGE1_PCT}% 미만으로 하락하여 수동 익절이 차단되었습니다: {detail_txt}"
                print(f"🛡️ [수동매도 차단] {Ticker} | {err_msg}", flush=True)
                _ack_manual_cmd(cmd_id, "REJECTED", err_msg)
                continue

        # ── 실제 시장가 매도 실행 (reduceOnly=True) ──
        _원장_컬럼타입_정규화(df)
        누적_추적기 = 직전누적실현손익(df)
        sold_levels: List[int] = []
        총실현손익 = 0.0
        총수익률합 = 0.0
        총체결수량 = 0.0
        총매도금액 = 0.0
        sheet_records: List[Optional[Dict[str, Any]]] = []

        for idx, row, 매수가, 현재수익률 in eligible_rows:
            차수 = int(row["차수"])
            매수수량 = float(row["매수수량"])
            매수금액 = float(row["매수금액"])
            try:
                raw_peak = row["최고수익률"] if "최고수익률" in row.index else None
                기존고점 = float(raw_peak) if raw_peak is not None and pd.notna(raw_peak) else 0.0
            except (TypeError, ValueError, KeyError):
                기존고점 = 0.0
            최고수익률 = max(기존고점, 현재수익률)

            try:
                order_result = bitgetX.create_market_sell_order(
                    symbol=Ticker, amount=매수수량, params={"reduceOnly": True}
                )
            except Exception as e:
                print(f"[수동 매도 주문 실패 - 차수 {차수}] {e}", flush=True)
                continue

            실제체결가, 실제체결수량, 실제체결금액 = 체결가_조회(
                Ticker, order_result, fallback_price=현재가, fallback_qty=매수수량
            )
            if 실제체결수량 <= 0:
                print(f"⚠️ [수동 매도 미체결 - 차수 {차수}] 원장 기록 생략 (보유 유지)", flush=True)
                continue
            df, 매수금액 = _부분체결_원장분할(df, idx, 실제체결수량)
            매도슬리피지 = 슬리피지_계산(현재가, 실제체결가)
            매도금액 = 실제체결금액
            수수료 = 매도금액 * 수수료율
            실현손익 = 매도금액 - 매수금액 - 수수료
            수익률 = (실현손익 / 매수금액) * 100.0 if 매수금액 else 0.0

            누적_추적기 += 실현손익
            현재누적손익 = 누적_추적기

            df.at[idx, "최고수익률"] = round(최고수익률, 4)
            df.at[idx, "매도날짜"] = 지금()
            df.at[idx, "매도가"] = 실제체결가
            df.at[idx, "매도수량"] = 실제체결수량
            df.at[idx, "매도금액"] = 매도금액
            df.at[idx, "매도시현재가"] = 현재가
            df.at[idx, "매도슬리피지%"] = round(매도슬리피지, 4)
            df.at[idx, "수수료"] = 수수료
            df.at[idx, "실현손익"] = 실현손익
            df.at[idx, "수익률"] = 수익률
            df.at[idx, "누적실현손익"] = 현재누적손익
            df.at[idx, "청산유형"] = "라이딩수동익절"

            sold_levels.append(차수)
            총실현손익 += 실현손익
            총수익률합 += 수익률
            총체결수량 += 실제체결수량
            총매도금액 += 매도금액

            sheet_records.append((
                차수, 실제체결가, 실제체결수량, 수수료, 실현손익, 수익률, 최고수익률
            ))

            # 쿨링 전 상위 차수 익절 시 잔여 공백 예약 점검
            try:
                st = 공백복원_상태로드(Ticker)
                st_orders = st.get("orders", [])
                st_prev = float(st.get("prev_price", 0.0))
                if st_orders and st_prev > 0 and 매수가 >= (st_prev * 0.999):
                    cleared_n = len(st_orders)
                    사유 = f"쿨링 전 상위 {차수}차수 수동 익절 ➔ 잔여 예약 {cleared_n}개 자동 클리어"
                    공백복원_종료_미매도차수_점검(Ticker, 사유=사유, 현재가=현재가)
            except Exception as e:
                print(f"⚠️ [수동매도 공백 복원 연동 오류] {e}", flush=True)

        if not sold_levels:
            _ack_manual_cmd(cmd_id, "REJECTED", "거래소 시장가 매도 주문 실행에 실패했습니다. 봇 로그를 확인하세요.")
            continue

        매매기록저장(df, file_name)
        수동매도발생 = True

        미실현_val, _, _, _, 사이클_val = 0.0, 0.0, 0.0, 0.0, 0.0
        회차_val = 1
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                미실현_val, _, _, _, 사이클_val = 총수익_계산(Ticker, 현재가)
                회차_val = 총수익_사이클회차_조회(Ticker)
            except Exception as e:
                print(f"[수동매도 시트전송 - 총수익 계산 실패] {e}")

        if len(sheet_records) == 1:
            lv, px, qty, fee_v, pnl_v, pct_v, pk_v = sheet_records[0]
            if sheet_logger is not None:
                sheet_logger.log_trade(
                    action="SELL",
                    symbol=Ticker,
                    level=f"{lv}차",
                    price=px,
                    amount=qty,
                    fee=fee_v,
                    pnl=pnl_v,
                    pnl_pct=pct_v,
                    event="MANUAL_RIDING_SELL",
                    note=f"🔥 라이딩 수동 익절 (고점 {pk_v:+.2f}%) | 미실현:{미실현_val:+.4f} | 사이클:{사이클_val:+.4f} ({회차_val}회차)"
                )
        else:
            batch_list = [
                _그리드_체결레코드(
                    "SELL", Ticker, lv, px, qty, fee=fee_v, pnl=pnl_v, pnl_pct=pct_v,
                    note=f"🔥 라이딩 일괄 수동 익절 (고점 {pk_v:+.2f}%) | 미실현:{미실현_val:+.4f} | 사이클:{사이클_val:+.4f} ({회차_val}회차)",
                    event="MANUAL_RIDING_SELL"
                )
                for (lv, px, qty, fee_v, pnl_v, pct_v, pk_v) in sheet_records
            ]
            _그리드_체결_일괄전송(batch_list)

        if OFFSET_RESCUE_ENABLE and OFFSET_INCLUDE_MANUAL_SELL:
            try:
                pos_pnl = sum(max(0.0, float(r[4])) for r in sheet_records)
                if pos_pnl > 0:
                    구제적립금_적립(Ticker, pos_pnl, 현재가, df=df, source_label=f"라이딩수동익절({len(sold_levels)}건)")
            except Exception as e:
                print(f"⚠️ [수동매도 구제적립금 적립 오류] {e}", flush=True)

        봇_상태_동기화(Ticker, 현재가=현재가)

        sold_levels_sorted = sorted(sold_levels)
        levels_label = f"{sold_levels_sorted[0]}차" if len(sold_levels_sorted) == 1 else f"{len(sold_levels_sorted)}개 차수 ({', '.join(str(x) + '차' for x in sold_levels_sorted)})"
        avg_pct = 총수익률합 / len(sold_levels_sorted)
        avg_fill_px = (총매도금액 / 총체결수량) if 총체결수량 > 0 else 현재가

        손익블록 = ""
        if TOTAL_PROFIT_TARGET_ENABLE:
            try:
                손익블록 = 총수익_텔레그램라인(Ticker, 현재가)
            except Exception:
                pass
        보유금라인 = 보유금_텔레그램라인(Ticker, df)
        당일손익라인 = 당일실현손익_텔레그램라인(Ticker, df)

        try:
            telegram_alert.SendMessage(
                f"🔥 *[{title_symbol}_라이딩 수동 익절 완료]*\n"
                f"━━━━━━━━━━━━━━━\n"
                f"📊 *종목*: `{Ticker}`\n"
                f"🔢 *청산 차수*: `{levels_label}`\n"
                f"💵 *시장가 / 평균체결가*: `{현재가:.6f}` / `{avg_fill_px:.6f} USDT`\n"
                f"📦 *총 체결수량*: `{총체결수량:.6f}` (`{총매도금액:.4f} USDT`)\n"
                f"✨ *【 실현 손익 】*: *`{총실현손익:+.4f} USDT`* (평균 `{avg_pct:+.4f}%`)\n"
                f"{손익블록}"
                f"{보유금라인}"
                f"🕒 *시간*: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
                f"{당일손익라인}"
                f"━━━━━━━━━━━━━━━"
            )
        except Exception as e:
            print(f"[수동매도 텔레그램 알림 실패] {e}")

        print(
            f"🔥 [수동익절 완료] {Ticker} {levels_label} | 평균체결가 {avg_fill_px:.{PRICE_LOG_DECIMALS}f} | "
            f"총손익 {총실현손익:+.4f} USDT | 평균 {avg_pct:+.4f}%",
            flush=True
        )
        _ack_manual_cmd(
            cmd_id,
            "EXECUTED",
            f"{levels_label} 수동 익절 완료 ({총실현손익:+.2f} USDT)",
            result={
                "sold_levels": sold_levels_sorted,
                "total_pnl": round(총실현손익, 4),
                "avg_pct": round(avg_pct, 4),
                "count": len(sold_levels_sorted),
            }
        )

    return 수동매도발생


# ===============================
# 메인 루프 (실시간 폴링 데몬)
# ===============================
# ======================================================
# 📊 일일 정산 (LS_Grid.py v4.1 방식 이식)
# ======================================================
# - 하루 1회, SETTLEMENT_HOUR_KST 시각에 직전 24시간 거래를 집계
# - 종목별 엑셀에 "일일정산" 시트를 만들어 날짜별 1행 누적
# - 텔레그램으로 종목별 상세 + 전체 합계 1건 발송
# - 10분마다 오던 하트비트를 대체한다 (알림 하루 1건)
SETTLEMENT_SHEET = "일일정산"
SETTLEMENT_HOUR_KST = 9          # KST 09:00 기준으로 하루를 끊는다
SETTLEMENT_COLUMNS = [
    "정산일", "매수건수", "매수수량", "매수금액(USDT)",
    "매도건수", "매도수량", "매도금액(USDT)",
    "그리드익절(USDT)", "공백손절(USDT)",
    "수수료(USDT)", "실현수익(USDT)", "누적수익(USDT)",
    "구제상계(USDT)",
]

_last_settlement_date = None     # 중복 발송 방지 (메모리)
SETTLEMENT_STATE_FILE = "/var/autobot/bitget_grid/.grid_bitget_last_settlement"  # 재기동 후에도 유지


def _kst_now():
    return datetime.now(KST)


def _정산_데이터_집계(df: pd.DataFrame, start_dt: datetime, end_dt: datetime) -> dict:
    """[start_dt, end_dt) 구간 거래 집계 (메모리 DataFrame 대상)."""
    empty_res = {
        "매수건수": 0, "매수수량": 0.0, "매수금액": 0.0,
        "매도건수": 0, "매도수량": 0.0, "매도금액": 0.0,
        "그리드건수": 0, "그리드수량": 0.0, "그리드금액": 0.0,
        "그리드수익": 0.0, "그리드수수료": 0.0,
        "구제상계건수": 0, "구제상계수량": 0.0, "구제상계금액": 0.0,
        "구제상계손실": 0.0, "구제상계수수료": 0.0,
        "공백손절건수": 0, "공백손절수량": 0.0, "공백손절금액": 0.0,
        "공백실현손실": 0.0, "공백수수료": 0.0,
        "수수료": 0.0, "실현수익": 0.0,
        "거래일수": 0, "거래일목록": set(),
    }
    if df is None or df.empty:
        return empty_res
    df = df[실매수_마스크(df)]
    if df.empty:
        return empty_res

    b = pd.to_datetime(df.get("매수날짜"), errors="coerce")
    s = pd.to_datetime(df.get("매도날짜"), errors="coerce")
    cs = start_dt.replace(tzinfo=None) if start_dt else datetime.min
    ce = end_dt.replace(tzinfo=None) if end_dt else datetime.max

    buy_mask = b.notna() & (b >= cs) & (b < ce)
    sell_mask = s.notna() & (s >= cs) & (s < ce)

    buy_df = df[buy_mask]
    sell_df = df[sell_mask]

    # 원장 행 분할('구제부분상계')은 원본 매수일자의 매수수량/금액은 보존하되 매수건수 중복 집계만 제외
    if "청산유형" in buy_df.columns and not buy_df.empty:
        buy_count_df = buy_df[buy_df["청산유형"].astype(str) != "구제부분상계"]
    else:
        buy_count_df = buy_df

    # 구간 내 실제 거래(매수 또는 매도)가 발생한 고유 일자 집계
    b_dates = set(b[buy_mask].dt.date)
    s_dates = set(s[sell_mask].dt.date)
    trade_dates = b_dates.union(s_dates)
    trading_days = len(trade_dates)

    def _sum(d, col):
        return round(float(pd.to_numeric(d.get(col), errors="coerce").fillna(0).sum()), 6)

    # 🟢 순수 그리드 익절 vs 🛟 구제 상계 소각 vs 🔴 공백복원 손절 분리
    # - 청산유형 컬럼이 명시되어 있으면 우선 참조
    # - 과거 데이터이거나 결측치인 경우: 실현손익 < 0 이면 공백복원손절, >= 0 이면 그리드익절
    pnl_series = pd.to_numeric(sell_df.get("실현손익"), errors="coerce").fillna(0.0)
    if "청산유형" in sell_df.columns:
        type_series = sell_df["청산유형"].astype(str)
        is_offset_trim = type_series.isin(["구제부분상계", "구제상계청산"])
        is_gap_cut = (~is_offset_trim) & (
            (type_series == "공백복원손절") | (sell_df["청산유형"].isna() & (pnl_series < 0))
        )
    else:
        is_offset_trim = pd.Series(False, index=sell_df.index, dtype=bool)
        is_gap_cut = pnl_series < 0

    offset_df = sell_df[is_offset_trim]
    gap_df = sell_df[is_gap_cut]
    grid_df = sell_df[~is_offset_trim & ~is_gap_cut]

    grid_pnl = _sum(grid_df, "실현손익")
    offset_pnl = _sum(offset_df, "실현손익")
    gap_pnl = _sum(gap_df, "실현손익")
    tot_pnl = _sum(sell_df, "실현손익")
    tot_fee = _sum(sell_df, "수수료")

    return {
        "매수건수": int(len(buy_count_df)), "매수수량": _sum(buy_df, "매수수량"),
        "매수금액": _sum(buy_df, "매수금액"),
        "매도건수": int(len(sell_df)), "매도수량": _sum(sell_df, "매도수량"),
        "매도금액": _sum(sell_df, "매도금액"),
        "그리드건수": int(len(grid_df)), "그리드수량": _sum(grid_df, "매도수량"),
        "그리드금액": _sum(grid_df, "매도금액"), "그리드수익": grid_pnl,
        "그리드수수료": _sum(grid_df, "수수료"),
        "구제상계건수": int(len(offset_df)), "구제상계수량": _sum(offset_df, "매도수량"),
        "구제상계금액": _sum(offset_df, "매도금액"), "구제상계손실": offset_pnl,
        "구제상계수수료": _sum(offset_df, "수수료"),
        "공백손절건수": int(len(gap_df)), "공백손절수량": _sum(gap_df, "매도수량"),
        "공백손절금액": _sum(gap_df, "매도금액"), "공백실현손실": gap_pnl,
        "공백수수료": _sum(gap_df, "수수료"),
        "수수료": tot_fee, "실현수익": tot_pnl,
        "거래일수": trading_days, "거래일목록": trade_dates,
    }


def _정산_집계(file_path: str, start_dt: datetime, end_dt: datetime) -> dict:
    """[start_dt, end_dt) 구간 거래 집계. 매수=매수날짜, 매도=매도날짜 기준 (하위 호환)."""
    try:
        df = pd.read_excel(file_path, engine="openpyxl", sheet_name=0)
    except Exception:
        return None
    if df.empty:
        return None
    return _정산_데이터_집계(df, start_dt, end_dt)


def _정산_시트갱신(file_path: str, 정산일: str, st: dict) -> float:
    """'일일정산' 시트에 1행 추가/갱신. 같은 날짜가 있으면 덮어쓴다. 누적수익 반환."""
    from openpyxl import load_workbook
    wb = load_workbook(file_path)
    if SETTLEMENT_SHEET not in wb.sheetnames:
        ws = wb.create_sheet(SETTLEMENT_SHEET)
        ws.append(SETTLEMENT_COLUMNS)
    ws = wb[SETTLEMENT_SHEET]

    # 기존 시트 헤더 확인 및 갱신 (신규 컬럼 반영)
    existing_headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    if existing_headers != SETTLEMENT_COLUMNS:
        for c, col_name in enumerate(SETTLEMENT_COLUMNS, start=1):
            ws.cell(row=1, column=c, value=col_name)

    cum_col_idx = SETTLEMENT_COLUMNS.index("누적수익(USDT)") + 1
    target_row, prev_cum = None, 0.0
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(row=r, column=1).value) == 정산일:
            target_row = r
            break
        try:
            val = ws.cell(row=r, column=cum_col_idx).value
            if val is not None:
                prev_cum = float(val)
        except Exception:
            pass

    cum = round(prev_cum + st["실현수익"], 6)
    row = [
        정산일, st["매수건수"], st["매수수량"], st["매수금액"],
        st["매도건수"], st["매도수량"], st["매도금액"],
        st.get("그리드수익", 0.0), st.get("공백실현손실", 0.0),
        st["수수료"], st["실현수익"], cum,
        st.get("구제상계손실", 0.0),
    ]
    if target_row:
        for i, v in enumerate(row, start=1):
            ws.cell(row=target_row, column=i, value=v)
    else:
        ws.append(row)
    wb.save(file_path)
    return cum


def _텔레그램_안전발송(text: str):
    """메시지 길이가 긴 경우 텔레그램 4,096자 제한을 고려해 안전하게 분할 전송."""
    MAX_LEN = 3800
    if len(text) <= MAX_LEN:
        telegram_alert.SendMessage(text)
        return

    chunks = []
    current = []
    current_len = 0
    for line in text.split("\n"):
        if current_len + len(line) + 1 > MAX_LEN:
            chunks.append("\n".join(current))
            current = [line]
            current_len = len(line)
        else:
            current.append(line)
            current_len += len(line) + 1
    if current:
        chunks.append("\n".join(current))

    for chunk in chunks:
        try:
            telegram_alert.SendMessage(chunk)
        except Exception as e:
            print(f"[정산 분할알림 전송 실패] {e}", flush=True)


def _포맷_일일_정산_섹션(
    title: str,
    daily_items: list,
    day2_items: list,
    day3_items: list,
    tot_daily: dict,
    tot_day2: dict,
    tot_day3: dict,
    date_1d: str,
    date_2d: str,
    date_3d: str,
) -> list:
    """
    일일 정산(최근 3일: 1일전, 2일전, 3일전) 전용 포맷터.
    - 순실현 손익과 함께 🟢 순수 그리드 익절, 🛟 구제 상계 소각, 🔴 공백복원 손절을 분리 표시.
    """
    sec = ["━━━━━━━━━━━━━━━", title]

    d2_map = {item[0]: item[1] for item in day2_items}
    d3_map = {item[0]: item[1] for item in day3_items}

    empty_stat = {
        "실현수익": 0.0, "매도건수": 0, "수수료": 0.0,
        "그리드건수": 0, "그리드수익": 0.0,
        "구제상계건수": 0, "구제상계손실": 0.0,
        "공백손절건수": 0, "공백실현손실": 0.0
    }

    def _day_block(tag, dt_str, st):
        p = "+" if st["실현수익"] >= 0 else ""
        lines = [
            f"  [{tag}({dt_str})] 순실현 {p}{st['실현수익']:,.4f} USDT (수수료 {st['수수료']:,.4f} USDT)"
        ]
        g_cnt = st.get("그리드건수", 0)
        g_profit = st.get("그리드수익", 0.0)
        g_avg = (g_profit / g_cnt) if g_cnt > 0 else 0.0
        g_p = "+" if g_profit >= 0 else ""
        lines.append(f"    • 🟢 순수 그리드 익절: {g_p}{g_profit:,.4f} USDT ({g_cnt}건 | 건당 +{g_avg:,.4f} USDT)")

        o_cnt = st.get("구제상계건수", 0)
        o_loss = st.get("구제상계손실", 0.0)
        if o_cnt > 0:
            lines.append(f"    • 🛟 구제 상계 소각:   {o_loss:,.4f} USDT ({o_cnt}건)")
        else:
            lines.append(f"    • 🛟 구제 상계 소각:   0.0000 USDT (0건)")

        c_cnt = st.get("공백손절건수", 0)
        c_loss = st.get("공백실현손실", 0.0)
        if c_cnt > 0:
            lines.append(f"    • 🔴 공백복원 손절:   {c_loss:,.4f} USDT ({c_cnt}건)")
        else:
            lines.append(f"    • ⚪ 공백복원 손절:   0.0000 USDT (0건)")
        return lines

    for name, st1, _ in daily_items:
        st2 = d2_map.get(name) or empty_stat
        st3 = d3_map.get(name) or empty_stat

        sec += [
            f"📌 {name}",
            f"  매수 {st1['매수건수']}건 | 수량 {st1['매수수량']:g} | {st1['매수금액']:,.2f} USDT",
            f"  매도 {st1['매도건수']}건 | 수량 {st1['매도수량']:g} | {st1['매도금액']:,.2f} USDT",
        ]
        sec += _day_block("1일전", date_1d, st1)
        sec += _day_block("2일전", date_2d, st2)
        sec += _day_block("3일전", date_3d, st3)
        sec.append("")

    # 다중 종목일 경우 합계 블록
    if len(daily_items) > 1:
        sec += [
            "📊 합계",
            f"  매수 {tot_daily['매수건수']}건 / {tot_daily['매수수량']:g} / {tot_daily['매수금액']:,.2f} USDT",
            f"  매도 {tot_daily['매도건수']}건 / {tot_daily['매도수량']:g} / {tot_daily['매도금액']:,.2f} USDT",
        ]
        sec += _day_block("1일전", date_1d, tot_daily)
        sec += _day_block("2일전", date_2d, tot_day2)
        sec += _day_block("3일전", date_3d, tot_day3)
        sec.append("")

    return sec


def 현재_롱포지션_현황_조회(Ticker: str) -> Optional[dict]:
    """
    거래소 fetch_positions로 Ticker의 현재 롱 포지션 상태를 상세 조회 (비트겟 앱 Positions 카드 정보).
    [반환] dict: {
        'symbol': str, 'side': str, 'contracts': float, 'entryPrice': float,
        'markPrice': float, 'notional': float, 'unrealizedPnl': float,
        'percentage': float (ROE %), 'margin': float, 'leverage': int,
        'marginMode': str,
    } 또는 None (API 오류 시)
    """
    try:
        positions = bitgetX.fetch_positions([Ticker])
        for pos in positions:
            sym = pos.get('symbol')
            # ccxt symbol 또는 raw info symbol 매칭
            raw_sym = pos.get('info', {}).get('symbol')
            target_clean = Ticker.replace('/', '').split(':')[0]
            if sym != Ticker and raw_sym != target_clean:
                continue

            contracts = float(pos.get('contracts', 0) or 0)
            if contracts <= 0:
                continue

            side = str(pos.get('side', '')).lower()
            hold_side = str(pos.get('info', {}).get('holdSide', '')).lower()
            if side != 'long' and hold_side != 'long':
                continue

            upnl = pos.get('unrealizedPnl')
            if upnl is None:
                upnl = pos.get('info', {}).get('unrealisedPnl', 0) or 0
            upnl = float(upnl)

            # ROE (%) 계산: ccxt percentage 또는 raw uplRatio
            roe = pos.get('percentage')
            if roe is None:
                upl_ratio = pos.get('info', {}).get('uplRatio')
                if upl_ratio is not None:
                    roe = float(upl_ratio) * 100.0
                else:
                    roe = 0.0
            else:
                roe = float(roe)

            entry_price = float(pos.get('entryPrice') or pos.get('info', {}).get('openPriceAvg') or 0.0)
            mark_price = float(pos.get('markPrice') or pos.get('info', {}).get('markPrice') or 0.0)
            notional = float(pos.get('notional') or pos.get('info', {}).get('notionalUsd') or 0.0)
            if notional == 0.0 and mark_price > 0 and contracts > 0:
                notional = mark_price * contracts

            margin = float(pos.get('initialMargin') or pos.get('collateral') or pos.get('info', {}).get('margin') or 0.0)
            leverage = int(pos.get('leverage') or pos.get('info', {}).get('leverage') or 1)
            margin_mode = str(pos.get('marginMode') or pos.get('marginType') or pos.get('info', {}).get('marginMode') or 'cross').capitalize()

            return {
                'symbol': Ticker,
                'side': 'Long',
                'contracts': contracts,
                'entryPrice': entry_price,
                'markPrice': mark_price,
                'notional': notional,
                'unrealizedPnl': upnl,
                'percentage': roe,
                'margin': margin,
                'leverage': leverage,
                'marginMode': margin_mode,
            }
        return {'symbol': Ticker, 'contracts': 0.0}
    except Exception as e:
        print(f"[현재 포지션 현황 조회 실패 - {Ticker}] {e}", flush=True)
        return None


def _포맷_포지션_현황_섹션() -> list:
    """
    일일 정산 메시지용 통합 롱 포지션 현황 섹션 (거래소 앱 Positions 탭 정보 포맷팅).
    미청산 차수들의 미실현 손익(Unrealized PnL) 및 ROE 표기.
    """
    sec = ["━━━━━━━━━━━━━━━", "5️⃣ [현재 포지션 및 미실현 손익]"]
    for ticker in 종목코드목록:
        name = ticker.split("/")[0]
        open_real_cnt = 0
        open_dummy_cnt = 0
        try:
            cfg = trade_config.get(ticker) or {}
            fp = cfg.get("file_name")
            if fp and os.path.exists(fp):
                _df = pd.read_excel(fp, engine="openpyxl", sheet_name=0)
                _open_df = _df[_df["매도날짜"].isnull()]
                open_real_cnt = int(실매수_마스크(_open_df).sum())
                open_dummy_cnt = int(더미행_마스크(_open_df).sum())
        except Exception:
            pass

        pos = 현재_롱포지션_현황_조회(ticker)
        if open_real_cnt > 0 and open_dummy_cnt > 0:
            open_info = f" (미청산 {open_real_cnt}개 차수 보유 / 더미 {open_dummy_cnt}개)"
        elif open_real_cnt > 0:
            open_info = f" (미청산 {open_real_cnt}개 차수 보유)"
        elif open_dummy_cnt > 0:
            open_info = f" (더미 {open_dummy_cnt}개)"
        else:
            open_info = ""
        if pos is None:
            sec += [
                f"📈 {name}{open_info}",
                f"  • 포지션: 조회 실패 (거래소 API 확인 필요)",
                "",
            ]
        elif pos.get("contracts", 0.0) <= 0:
            sec += [
                f"📈 {name}",
                f"  • 포지션: 보유 포지션 없음 (0.0 USDT)",
                "",
            ]
        else:
            pnl = pos["unrealizedPnl"]
            pnl_p = "+" if pnl >= 0 else ""
            roe = pos["percentage"]
            roe_p = "+" if roe >= 0 else ""
            sec += [
                f"📈 {name}{open_info}",
                f"  • 🧊 그리드 미실현 손익: {pnl_p}{pnl:,.4f} USDT (ROE {roe_p}{roe:,.2f}%)",
                f"  • 🎯 진입 평단가: {pos['entryPrice']:,.4f} | 현재 시장가: {pos['markPrice']:,.4f} USDT",
                f"  • 📦 포지션 규모: {pos['notional']:,.2f} USDT ({pos['contracts']:g} {name} | {pos['side']} {pos['leverage']}x {pos['marginMode']})",
                "",
            ]
    return sec


def _포맷_정산_섹션(
    title: str,
    item_list: list,
    total_stat: dict,
    profit_label: str = "실현수익",
    days: Optional[int] = None,
    show_divider: bool = True,
    item_days_map: Optional[dict] = None,
) -> list:
    """
    특정 구간(주간/월간/전체)의 상세 및 합계 블록 서식 생성.
    - 🟢 순수 그리드 익절
    - 🔴 공백복원 손절
    - ⚖️ 순실현손익(또는 누적수익)
    을 명확하게 분리 표기.
    """
    sec = []
    if show_divider:
        sec.append("━━━━━━━━━━━━━━━")
    sec.append(title)

    for name, st, _ in item_list:
        p = "+" if st["실현수익"] >= 0 else ""
        g_cnt = st.get("그리드건수", 0)
        g_profit = st.get("그리드수익", 0.0)
        g_avg = (g_profit / g_cnt) if g_cnt > 0 else 0.0

        it_days = (item_days_map.get(name) if item_days_map else None)
        if it_days is None:
            it_days = st.get("거래일수")
        if it_days is None:
            it_days = days

        if it_days and it_days > 0:
            g_day_avg = g_profit / it_days
            grid_line = (
                f"  • 🟢 순수 그리드 익절: +{g_profit:,.4f} USDT "
                f"({g_cnt}건 | 건당 +{g_avg:,.4f} USDT | 일평균 +{g_day_avg:,.4f} USDT ({it_days}일 기준))"
            )
        else:
            grid_line = f"  • 🟢 순수 그리드 익절: +{g_profit:,.4f} USDT ({g_cnt}건 | 건당 +{g_avg:,.4f} USDT)"

        o_cnt = st.get("구제상계건수", 0)
        o_loss = st.get("구제상계손실", 0.0)
        if o_cnt > 0:
            offset_line = f"  • 🛟 구제 상계 소각:   {o_loss:,.4f} USDT ({o_cnt}건)"
        else:
            offset_line = f"  • 🛟 구제 상계 소각:   0.0000 USDT (0건)"

        c_cnt = st.get("공백손절건수", 0)
        c_loss = st.get("공백실현손실", 0.0)
        if c_cnt > 0:
            gap_line = f"  • 🔴 공백복원 손절:   {c_loss:,.4f} USDT ({c_cnt}건)"
        else:
            gap_line = f"  • ⚪ 공백복원 손절:   0.0000 USDT (0건)"

        sec += [
            f"📌 {name}",
            f"  매수 {st['매수건수']}건 | 수량 {st['매수수량']:g} | {st['매수금액']:,.2f} USDT",
            f"  매도 {st['매도건수']}건 | 수량 {st['매도수량']:g} | {st['매도금액']:,.2f} USDT",
            grid_line,
            offset_line,
            gap_line,
            f"  • ⚖️ {profit_label}: {p}{st['실현수익']:,.4f} USDT (수수료 {st['수수료']:,.4f} USDT)",
        ]
        sec.append("")

    # 종목이 2개 이상일 때만 전체 합계 블록 출력
    if len(item_list) > 1:
        tp = total_stat["실현수익"]
        p = "+" if tp >= 0 else ""
        tot_g_cnt = total_stat.get("그리드건수", 0)
        tot_g_profit = total_stat.get("그리드수익", 0.0)
        tot_g_avg = (tot_g_profit / tot_g_cnt) if tot_g_cnt > 0 else 0.0

        tot_days = total_stat.get("거래일수") if (total_stat.get("거래일수") is not None and total_stat.get("거래일수") > 0) else days
        if tot_days and tot_days > 0:
            tot_g_day_avg = tot_g_profit / tot_days
            tot_grid_line = (
                f"  • 🟢 순수 그리드 익절: +{tot_g_profit:,.4f} USDT "
                f"({tot_g_cnt}건 | 건당 +{tot_g_avg:,.4f} USDT | 일평균 +{tot_g_day_avg:,.4f} USDT ({tot_days}일 기준))"
            )
        else:
            tot_grid_line = f"  • 🟢 순수 그리드 익절: +{tot_g_profit:,.4f} USDT ({tot_g_cnt}건 | 건당 +{tot_g_avg:,.4f} USDT)"

        tot_o_cnt = total_stat.get("구제상계건수", 0)
        tot_o_loss = total_stat.get("구제상계손실", 0.0)
        if tot_o_cnt > 0:
            tot_offset_line = f"  • 🛟 구제 상계 소각:   {tot_o_loss:,.4f} USDT ({tot_o_cnt}건)"
        else:
            tot_offset_line = f"  • 🛟 구제 상계 소각:   0.0000 USDT (0건)"

        tot_c_cnt = total_stat.get("공백손절건수", 0)
        tot_c_loss = total_stat.get("공백실현손실", 0.0)
        if tot_c_cnt > 0:
            tot_gap_line = f"  • 🔴 공백복원 손절:   {tot_c_loss:,.4f} USDT ({tot_c_cnt}건)"
        else:
            tot_gap_line = f"  • ⚪ 공백복원 손절:   0.0000 USDT (0건)"

        sec += [
            "📊 합계",
            f"  매수 {total_stat['매수건수']}건 / {total_stat['매수수량']:g} / {total_stat['매수금액']:,.2f} USDT",
            f"  매도 {total_stat['매도건수']}건 / {total_stat['매도수량']:g} / {total_stat['매도금액']:,.2f} USDT",
            tot_grid_line,
            tot_offset_line,
            tot_gap_line,
            f"  • 💰 {profit_label}: {p}{tp:,.4f} USDT (수수료 {total_stat['수수료']:,.4f} USDT)",
            "",
        ]
    return sec


def 일일정산_실행(정산일: str, start_dt: datetime = None, end_dt: datetime = None):
    """종목별 집계 (일일 3일치/주간/월간/전체) → 시트 갱신 → 텔레그램 통합 발송."""
    if end_dt is None:
        now = _kst_now()
        end_dt = now.replace(hour=SETTLEMENT_HOUR_KST, minute=0, second=0, microsecond=0)
    if start_dt is None:
        start_dt = end_dt - timedelta(days=1)

    daily_start = start_dt
    day2_start = end_dt - timedelta(days=2)
    day2_end = end_dt - timedelta(days=1)
    day3_start = end_dt - timedelta(days=3)
    day3_end = end_dt - timedelta(days=2)

    date_day2 = (end_dt - timedelta(days=1)).strftime("%Y-%m-%d")
    date_day3 = (end_dt - timedelta(days=2)).strftime("%Y-%m-%d")

    weekly_start = end_dt - timedelta(days=7)
    monthly_start = end_dt - timedelta(days=30)
    total_start = datetime(2000, 1, 1)

    daily_items = []
    day2_items = []
    day3_items = []
    weekly_items = []
    monthly_items = []
    total_items = []

    def _calc_total(items):
        t = {
            "매수건수": 0, "매수수량": 0.0, "매수금액": 0.0,
            "매도건수": 0, "매도수량": 0.0, "매도금액": 0.0,
            "그리드건수": 0, "그리드수량": 0.0, "그리드금액": 0.0,
            "그리드수익": 0.0, "그리드수수료": 0.0,
            "구제상계건수": 0, "구제상계수량": 0.0, "구제상계금액": 0.0,
            "구제상계손실": 0.0, "구제상계수수료": 0.0,
            "공백손절건수": 0, "공백손절수량": 0.0, "공백손절금액": 0.0,
            "공백실현손실": 0.0, "공백수수료": 0.0,
            "수수료": 0.0, "실현수익": 0.0,
            "거래일수": 0,
        }
        all_trade_dates = set()
        for _, st, _ in items:
            t["매수건수"] += st["매수건수"]; t["매수수량"] += st["매수수량"]; t["매수금액"] += st["매수금액"]
            t["매도건수"] += st["매도건수"]; t["매도수량"] += st["매도수량"]; t["매도금액"] += st["매도금액"]
            t["그리드건수"] += st.get("그리드건수", 0); t["그리드수량"] += st.get("그리드수량", 0.0); t["그리드금액"] += st.get("그리드금액", 0.0)
            t["그리드수익"] += st.get("그리드수익", 0.0); t["그리드수수료"] += st.get("그리드수수료", 0.0)
            t["구제상계건수"] += st.get("구제상계건수", 0); t["구제상계수량"] += st.get("구제상계수량", 0.0); t["구제상계금액"] += st.get("구제상계금액", 0.0)
            t["구제상계손실"] += st.get("구제상계손실", 0.0); t["구제상계수수료"] += st.get("구제상계수수료", 0.0)
            t["공백손절건수"] += st.get("공백손절건수", 0); t["공백손절수량"] += st.get("공백손절수량", 0.0); t["공백손절금액"] += st.get("공백손절금액", 0.0)
            t["공백실현손실"] += st.get("공백실현손실", 0.0); t["공백수수료"] += st.get("공백수수료", 0.0)
            t["수수료"] += st["수수료"];   t["실현수익"] += st["실현수익"]
            dates = st.get("거래일목록")
            if isinstance(dates, set):
                all_trade_dates.update(dates)
            elif isinstance(dates, (list, tuple)):
                all_trade_dates.update(dates)
        t["거래일수"] = len(all_trade_dates)
        return t

    total_cum_daily = 0.0
    ref_end = end_dt.replace(tzinfo=None) if end_dt else datetime.now()
    overall_min_date = None
    item_total_days = {}

    for ticker in 종목코드목록:
        cfg = trade_config.get(ticker) or {}
        fp = cfg.get("file_name")
        if not fp or not os.path.exists(fp):
            continue

        try:
            df = 매매기록불러오기(fp)
        except Exception as e:
            print(f"   ⚠️ {ticker} 엑셀 로딩 실패: {e}", flush=True)
            continue

        if df.empty:
            continue

        st_daily = _정산_데이터_집계(df, daily_start, end_dt)
        st_day2 = _정산_데이터_집계(df, day2_start, day2_end)
        st_day3 = _정산_데이터_집계(df, day3_start, day3_end)
        st_weekly = _정산_데이터_집계(df, weekly_start, end_dt)
        st_monthly = _정산_데이터_집계(df, monthly_start, end_dt)
        st_total = _정산_데이터_집계(df, total_start, end_dt)

        cum = _정산_시트갱신(fp, 정산일, st_daily)
        _엑셀캐시_갱신(fp, df)
        total_cum_daily += cum

        # 종목 첫 거래일 계산 (전체 정산 일일 평균용 - 실매수/실매도 행만 기준)
        real_df = df[실매수_마스크(df)]
        b_dates = pd.to_datetime(real_df.get("매수날짜"), errors="coerce").dropna()
        s_dates = pd.to_datetime(real_df.get("매도날짜"), errors="coerce").dropna()
        all_dates = pd.concat([b_dates, s_dates])
        if not all_dates.empty:
            t_min = all_dates.min()
            if hasattr(t_min, "tz_localize") and t_min.tzinfo is not None:
                t_min = t_min.tz_localize(None)
            t_days = max(1, (ref_end.date() - t_min.date()).days)
            if overall_min_date is None or t_min < overall_min_date:
                overall_min_date = t_min
        else:
            t_days = 1

        name = ticker.split("/")[0]
        item_total_days[name] = t_days

        daily_items.append((name, st_daily, cum))
        day2_items.append((name, st_day2, None))
        day3_items.append((name, st_day3, None))
        weekly_items.append((name, st_weekly, None))
        monthly_items.append((name, st_monthly, None))
        total_items.append((name, st_total, None))

    tot_daily = _calc_total(daily_items)
    tot_day2 = _calc_total(day2_items)
    tot_day3 = _calc_total(day3_items)
    tot_weekly = _calc_total(weekly_items)
    tot_monthly = _calc_total(monthly_items)
    tot_total = _calc_total(total_items)

    tot_total_days = max(1, (ref_end.date() - overall_min_date.date()).days) if overall_min_date else 1

    main_symbol = 종목코드목록[0].split("/")[0] if len(종목코드목록) == 1 else ""
    header_title = f"🏁 *[비트겟 그리드봇 종합 정산 ({main_symbol})]*" if main_symbol else "🏁 *[비트겟 그리드봇 종합 정산]*"
    lines = [
        header_title,
        f"📅 {정산일} (KST {SETTLEMENT_HOUR_KST}시 기준)",
    ]

    # 1️⃣ [일일 정산] (1일전/2일전/3일전 통합)
    date_1d = 정산일
    lines += _포맷_일일_정산_섹션(
        "1️⃣ [일일 정산]",
        daily_items, day2_items, day3_items,
        tot_daily, tot_day2, tot_day3,
        date_1d, date_day2, date_day3,
    )

    # 2️⃣ [주간 정산] (최근 7일 / 거래 N일)
    주간_거래일수 = tot_weekly.get("거래일수", 0) if len(weekly_items) > 1 else (weekly_items[0][1].get("거래일수", 0) if weekly_items else 0)
    lines += _포맷_정산_섹션(
        f"2️⃣ [주간 정산] (최근 7일 / 거래 {주간_거래일수}일)",
        weekly_items, tot_weekly,
        profit_label="주간 순실현손익",
        days=주간_거래일수,
    )

    # 3️⃣ [월간 정산] (최근 30일 / 거래 N일)
    월간_거래일수 = tot_monthly.get("거래일수", 0) if len(monthly_items) > 1 else (monthly_items[0][1].get("거래일수", 0) if monthly_items else 0)
    lines += _포맷_정산_섹션(
        f"3️⃣ [월간 정산] (최근 30일 / 거래 {월간_거래일수}일)",
        monthly_items, tot_monthly,
        profit_label="월간 순실현손익",
        days=월간_거래일수,
    )

    # 4️⃣ [전체 정산] (전체 기간: N일)
    lines += _포맷_정산_섹션(
        f"4️⃣ [전체 정산] (전체 기간: {tot_total_days}일)",
        total_items, tot_total,
        profit_label="누적 순실현손익",
        days=tot_total_days,
        item_days_map=item_total_days
    )

    # 5️⃣ [현재 포지션 및 미실현 손익]
    try:
        lines += _포맷_포지션_현황_섹션()
    except Exception as e:
        print(f"[포지션 현황 섹션 생성 실패] {e}", flush=True)

    # 💼 [종합 손익 대시보드 요약] (순수 그리드 익절 vs 구제 상계 소각 vs 공백 손절 vs 현재 미실현 손익)
    lines.append("━━━━━━━━━━━━━━━")
    lines.append("💼 [종합 손익 대시보드 요약]")
    tot_all_g_profit = tot_total.get("그리드수익", 0.0)
    tot_all_o_loss = tot_total.get("구제상계손실", 0.0)
    tot_all_o_cnt = tot_total.get("구제상계건수", 0)
    tot_all_c_loss = tot_total.get("공백실현손실", 0.0)
    lines.append(f"  • 🟢 누적 그리드 익절: +{tot_all_g_profit:,.4f} USDT")
    if tot_all_o_cnt > 0:
        lines.append(f"  • 🛟 누적 구제 상계 소각: {tot_all_o_loss:,.4f} USDT ({tot_all_o_cnt}건)")
    else:
        lines.append("  • 🛟 누적 구제 상계 소각: 0.0000 USDT (0건)")
    if tot_all_c_loss < 0:
        lines.append(f"  • 🔴 누적 공백 손절:   {tot_all_c_loss:,.4f} USDT")
    else:
        lines.append(f"  • ⚪ 누적 공백 손절:   0.0000 USDT")

    tot_pool_usdt = 0.0
    for ticker in 종목코드목록:
        try:
            tot_pool_usdt += float(구제적립금_상태로드(ticker).get("offset_pool_usdt", 0.0))
        except Exception:
            pass
    lines.append(f"  • 🏦 구제 적립금 잔액: {tot_pool_usdt:,.4f} USDT")

    # 미실현 손익 합산
    total_unrealized = 0.0
    has_pos_data = False
    for ticker in 종목코드목록:
        pos = 현재_롱포지션_현황_조회(ticker)
        if pos and pos.get("contracts", 0.0) > 0:
            total_unrealized += float(pos.get("unrealizedPnl", 0.0) or 0.0)
            has_pos_data = True
    if has_pos_data:
        unr_p = "+" if total_unrealized >= 0 else ""
        lines.append(f"  • 🧊 현재 미실현 손익: {unr_p}{total_unrealized:,.4f} USDT")
    else:
        lines.append("  • 🧊 현재 미실현 손익: 0.0000 USDT (보유 포지션 없음)")

    # 현재 보유금 현황
    try:
        총진입, 잔여, 총보유 = 전체_보유금_현황_조회()
        if 잔여 is not None and 총보유 is not None:
            lines.append(f"  • 💼 계좌 잔고 현황: [포지션 {총진입:,.2f} + 잔여 {잔여:,.2f} = 총 {총보유:,.2f} USDT]")
        else:
            lines.append(f"  • 💼 계좌 잔고 현황: [포지션 {총진입:,.2f} + 잔여 조회실패 = 총 N/A USDT]")
    except Exception as e:
        print(f"[보유금 현황 조회 실패] {e}", flush=True)

    # 🔎 봇 정상 가동 중 (메시지의 가장 마지막!)
    lines.append(f"🔎 봇 정상 가동 중 ({지금().strftime('%Y-%m-%d %H:%M:%S')})")


    msg = "\n".join(lines)
    print(msg, flush=True)
    try:
        _텔레그램_안전발송(msg)
    except Exception as e:
        print(f"[정산 알림 발송 실패] {e}", flush=True)


def 일일정산_체크및실행():
    """KST SETTLEMENT_HOUR_KST 를 지났고 오늘 아직 정산 안 했으면 실행."""
    global _last_settlement_date
    now = _kst_now()
    # 정산 대상일 = 직전 09:00 이 속한 날. 09시 이전이면 아직 실행하지 않는다.
    anchor = now.replace(hour=SETTLEMENT_HOUR_KST, minute=0, second=0, microsecond=0)
    if now < anchor:
        return
    정산일 = anchor.strftime("%Y-%m-%d")

    if _last_settlement_date == 정산일:
        return

    # ★ 워치독이 봇을 재기동하면 메모리 변수가 초기화되므로, 같은 날 정산이
    #   반복 발송될 수 있다. 상태 파일로 재기동 후에도 중복을 막는다.
    try:
        if os.path.exists(SETTLEMENT_STATE_FILE):
            with open(SETTLEMENT_STATE_FILE) as f:
                if f.read().strip() == 정산일:
                    _last_settlement_date = 정산일
                    return
    except Exception as e:
        print(f"[정산 상태파일 읽기 실패] {e}", flush=True)

    _last_settlement_date = 정산일
    일일정산_실행(정산일, anchor - timedelta(days=1), anchor)

    try:
        with open(SETTLEMENT_STATE_FILE, "w") as f:
            f.write(정산일)
    except Exception as e:
        print(f"[정산 상태파일 기록 실패] {e}", flush=True)


def main_loop():
    """
    봇의 핵심 루프
    - shutdown_requested가 True가 될 때까지 무한 반복
    - 매 POLL_INTERVAL초마다 종목별로 매도 → 매수 순서 체크
    - 예외 발생 시 지수 백오프로 재시도
    - HEARTBEAT_INTERVAL마다 텔레그램으로 생존 신호 전송
    - PRICE_LOG_INTERVAL 폴링마다 콘솔/로그에 현재가 출력 
    - TOTAL_PROFIT_CHECK_INTERVAL 폴링마다 총 수익 목표 체크 
    """
    global shutdown_requested

    print(f"🚀 비트겟 그리드 봇 실시간 모드 시작")
    print(f"   - 폴링 주기: {POLL_INTERVAL}초")
    print(f"   - 하트비트: {HEARTBEAT_INTERVAL}초")
    print(f"   - 가격 출력: {PRICE_LOG_INTERVAL * POLL_INTERVAL}초마다 (PRICE_LOG_INTERVAL={PRICE_LOG_INTERVAL})")
    print(f"   - 체결가 조회: 최대 {FILL_FETCH_RETRIES}회 재시도, {FILL_FETCH_DELAY}초 간격")
    if TRAILING_ENABLE:
        print(f"   - 트레일링 매도: 1차보존 +{TRAIL_STAGE1_PCT}% / 2차활성 +{TRAIL_STAGE2_PCT}% (고점 -{TRAIL_DISTANCE_PCT}%)")
    else:
        print(f"   - 트레일링 매도: 비활성 (고정 매도간격)")
    print(
        f"   - 매도 안전장치: 하한 +{MIN_SELL_PROFIT_PCT}% | 이상틱 ±{SPIKE_TICK_PCT}% ({SPIKE_CONFIRM_TICKS}틱 확인) | "
        f"주문 {SELL_ORDER_MODE} (슬리피지 한도 {MAX_SELL_SLIPPAGE_PCT}%) | 미체결 원장기록 차단"
    )
    if BUY_COOLDOWN_ENABLE:
        print(
            f"   - 매수 쿨링: {BUY_COOLDOWN_WINDOW_SEC // 60}분 내 "
            f"고유차수 {BUY_COOLDOWN_BUY_COUNT}개 → {BUY_COOLDOWN_PAUSE_SEC // 60}분 금지 + 하이브리드 rebase"
        )
    else:
        print(f"   - 매수 쿨링: 비활성")
    _gap_mode_console = {
        "NO_CUT_WITH_DUMMY": "무손절 + 잔고부족 더미전환",
        "AUTO_BY_FUNDS"    : "잔고충분시 무손절(자동)",
        "ALWAYS"           : "무조건 손절",
        "NEVER"            : "손절금지(무손절)",
    }.get(GAP_CUT_MODE, GAP_CUT_MODE)
    if GAP_RECONSTRUCTION_ENABLE:
        print(f"   - 공백 복원: 활성 [모드: {GAP_CUT_MODE} ({_gap_mode_console})] (최대 {MAX_GAP_CUT_LEVELS}개 캡 + 그물망)")
    else:
        print(f"   - 공백 복원: 비활성")
    if OFFSET_RESCUE_ENABLE:
        print(
            f"   - D 전략(구제상계): 활성 [{OFFSET_TRIM_MODE}] "
            f"기준 {OFFSET_TARGET_LOSS_PCT:g}% | 적립 {int(round(OFFSET_PROFIT_SAVE_RATIO * 100))}% | "
            f"부분최소 {MIN_OFFSET_ORDER_USDT:g} / 더스트 {MIN_REMAINING_DUST_USDT:g} / 전량최소 {MIN_OFFSET_FULL_ORDER_USDT:g} USDT | "
            f"대상0개초기화 {'ON' if OFFSET_RESET_POOL_WHEN_NO_TARGET else 'OFF'} / 사이클초기화 {'ON' if OFFSET_RESET_POOL_ON_CYCLE_CLEAR else 'OFF'}"
        )
    else:
        print(f"   - D 전략(구제상계): 비활성")
    if EXTERNAL_RESERVE_ENABLE:
        print(
            f"   - 떨사오팔 유보금 보호: 활성 (대상={EXTERNAL_RESERVE_STOCK_CODES}, "
            f"40일고점 -{int(round(EXTERNAL_RESERVE_HIGH_DROP_THRESHOLD * 100))}% 시 {EXTERNAL_RESERVE_HIGH_DROP_MULTIPLIER:g}x / "
            f"일반 1.0x, 버퍼 +{int(round((EXTERNAL_RESERVE_BUFFER_RATIO - 1.0) * 100))}%)"
        )
    else:
        print(f"   - 떨사오팔 유보금 보호: 비활성")
    if TOTAL_PROFIT_TARGET_ENABLE:
        print(f"   - 총 수익 목표: {TOTAL_PROFIT_TARGET_USDT} USDT 도달 시 전체 청산 (소스={PROFIT_SOURCE}, 후속={TOTAL_PROFIT_AFTER_LIQUIDATION})")
    else:
        print(f"   - 총 수익 목표: 비활성화 (TOTAL_PROFIT_TARGET_ENABLE=False)")
    if TREND_RIDING_ENABLE:
        _sell_mode_label = {
            "PROFIT_RATIO": f"고점 +{RIDING_PROFIT_LOCK_ACTIVATE_PCT}% 이상 수익의 {int(round(RIDING_PROFIT_LOCK_RATIO * 100))}% 보존 (미만 +{TRAIL_STAGE1_PCT}%)",
            "STEP_LOCK"   : f"{RIDING_STEP_UNIT_PCT:g}% 계단 상향 (버퍼 +{RIDING_STEP_BUFFER_PCT:g}%p, 미만 +{TRAIL_STAGE1_PCT}%)",
            "STAGE1_ONLY" : f"{TRAIL_STAGE1_PCT}% 보존선 하회 시만 매도",
            "ALL"         : "1단계+2단계 모두 허용",
            "OFF"         : "100% 홀딩 (모든 매도 금지)",
        }.get(TREND_RIDING_SELL_MODE, TREND_RIDING_SELL_MODE)
        _exit_sell_label = {
            "TRAILING" : f"종료 시점 기준 2단계 트레일링 (+{TRAIL_STAGE1_PCT}% 보존 / +{TRAIL_STAGE2_PCT}% 고점-{TRAIL_DISTANCE_PCT}%)",
            "IMMEDIATE": f"종료 시점 +{TRAIL_STAGE1_PCT}% 이상 즉시 익절",
        }.get(TREND_RIDING_EXIT_SELL_MODE, TREND_RIDING_EXIT_SELL_MODE)
        print(f"   - 3-State 엔진: 활성화 (1시간봉 5MA -{TREND_EXIT_BUFFER_PCT}% 지지선 이탈 필터)")
        print(f"   - 라이딩 중 매도: [{TREND_RIDING_SELL_MODE}] {_sell_mode_label}")
        print(f"   - 라이딩 종료 시 매도: [{TREND_RIDING_EXIT_SELL_MODE}] {_exit_sell_label}")
    else:
        print(f"   - 3-State 엔진: 비활성화 (기존 그리드)")
    print(f"   - 종목: {종목코드목록}", flush=True)

    # 종목별 엑셀 파일 초기화 및 레거시 더미 이관 (시작 알림의 기준가 조회보다 먼저)
    _init_prices: Dict[str, float] = {}
    for Ticker in 종목코드목록:
        try:
            initialize_excel_file(trade_config[Ticker]["file_name"])
            _레거시_더미JSON_원장이관(Ticker)
        except Exception as e:
            print(f"[파일 초기화/더미 이관 실패] {Ticker} / {e}")
        try:
            총수익_baseline_부트스트랩(Ticker)
        except Exception as e:
            print(f"[baseline 부트스트랩 실패] {Ticker} / {e}")
        _px_init = 0.0
        try:
            _px_init = 현재가조회(Ticker)
            if _px_init > 0:
                _init_prices[Ticker] = _px_init
        except Exception as e:
            print(f"[시작 시 현재가 조회 실패] {Ticker} / {e}")
        try:
            if OFFSET_RESCUE_ENABLE:
                구제적립금_상태로드(Ticker, auto_init=True)
                if OFFSET_RESET_POOL_WHEN_NO_TARGET and _px_init > 0:
                    구제적립금_대상없음_자동초기화(
                        Ticker,
                        _px_init,
                        reason="봇 시작 시 구제대상 0개",
                        send_telegram=False,
                        sync=False,
                    )
        except Exception as e:
            print(f"[구제적립금 상태 초기화 실패] {Ticker} / {e}")
        try:
            봇_상태_동기화(Ticker, 현재가=_px_init)
        except Exception as e:
            print(f"[시작 시 봇 상태 동기화 실패] {Ticker} / {e}")

    # 시작 알림
    try:
        _sell_mode_desc = {
            "PROFIT_RATIO": f"고점 +{RIDING_PROFIT_LOCK_ACTIVATE_PCT}%↑ 시 수익 {int(round(RIDING_PROFIT_LOCK_RATIO * 100))}% 보존 / 미만 +{TRAIL_STAGE1_PCT}%",
            "STEP_LOCK"   : f"{RIDING_STEP_UNIT_PCT:g}% 단위 계단 상향 (버퍼 +{RIDING_STEP_BUFFER_PCT:g}%p)",
            "STAGE1_ONLY" : f"+{TRAIL_STAGE1_PCT}% 보존선 하회 시만 매도 (우상향 홀딩)",
            "ALL"         : f"1/2단계 트레일링 전체 허용",
            "OFF"         : f"100% 홀딩 (매도 전면 금지)",
        }.get(TREND_RIDING_SELL_MODE, TREND_RIDING_SELL_MODE)
        _exit_sell_desc = {
            "TRAILING" : f"종료 시점 기준 트레일링 (1차+{TRAIL_STAGE1_PCT}% / 2차+{TRAIL_STAGE2_PCT}% 고점-{TRAIL_DISTANCE_PCT}%)",
            "IMMEDIATE": f"종료 시점 +{TRAIL_STAGE1_PCT}% 이상 즉시 익절",
        }.get(TREND_RIDING_EXIT_SELL_MODE, TREND_RIDING_EXIT_SELL_MODE)
        trend_line = (
            f"🚀 3-State 엔진: `1시간봉 5MA 추세 라이딩` (이탈: -{TREND_EXIT_BUFFER_PCT}% 하회)\n"
            f"🔄 라이딩 중 매도: `[{TREND_RIDING_SELL_MODE}] {_sell_mode_desc}`\n"
            f"🏁 라이딩 종료 매도: `[{TREND_RIDING_EXIT_SELL_MODE}] {_exit_sell_desc}`\n"
            if TREND_RIDING_ENABLE else "🚀 3-State 엔진: `비활성`\n"
        )
        trail_line = (
            f"📍 트레일링: 1차`+{TRAIL_STAGE1_PCT}%` 보존 / 2차`+{TRAIL_STAGE2_PCT}%` 활성(고점`-{TRAIL_DISTANCE_PCT}%`)\n"
            if TRAILING_ENABLE else "📍 트레일링: `비활성`\n"
        )
        cool_line = (
            f"🧊 쿨링: `{BUY_COOLDOWN_WINDOW_SEC // 60}분 고유차수 {BUY_COOLDOWN_BUY_COUNT}개` "
            f"→ `{BUY_COOLDOWN_PAUSE_SEC // 60}분` + 하이브리드 rebase (>A 즉시/≤A 저점반등)\n"
            if BUY_COOLDOWN_ENABLE else "🧊 쿨링: `비활성`\n"
        )
        _gap_mode_desc = {
            "NO_CUT_WITH_DUMMY": "무손절 + 잔고부족 더미전환",
            "AUTO_BY_FUNDS"    : "잔고충분시 무손절(자동)",
            "ALWAYS"           : "무조건 손절",
            "NEVER"            : "손절금지(무손절)",
        }.get(GAP_CUT_MODE, GAP_CUT_MODE)
        gap_line = (
            f"🌪️ 공백 복원: `활성 [모드: {GAP_CUT_MODE} ({_gap_mode_desc})]` (최대 {MAX_GAP_CUT_LEVELS}개 캡 + 그물망)\n"
            if GAP_RECONSTRUCTION_ENABLE else "🌪️ 공백 복원: `비활성`\n"
        )
        _pool_init_sum = 0.0
        for t in 종목코드목록:
            try:
                _pool_init_sum += float(구제적립금_상태로드(t).get("offset_pool_usdt", 0.0))
            except Exception:
                pass
        offset_line = (
            f"🛟 D 전략(구제상계): `활성 [{OFFSET_TRIM_MODE}]` "
            f"(기준 `{OFFSET_TARGET_LOSS_PCT:g}%` / 적립 `{int(round(OFFSET_PROFIT_SAVE_RATIO * 100))}%` / "
            f"부분 `{MIN_OFFSET_ORDER_USDT:g}`·더스트 `{MIN_REMAINING_DUST_USDT:g}` USDT / "
            f"보유풀 `{_pool_init_sum:,.2f} USDT`)\n"
            if OFFSET_RESCUE_ENABLE else "🛟 D 전략(구제상계): `비활성`\n"
        )
        price_lines = ""
        profit_lines = ""
        balance_lines = ""
        for t in 종목코드목록:
            px = _init_prices.get(t, 0.0) or 현재가조회(t)
            if px <= 0:
                try:
                    _df = 매매기록불러오기(trade_config[t]["file_name"])
                    if _df is not None and not _df.empty:
                        _cleared = _df[_df["매수가"].notna()]
                        if not _cleared.empty:
                            px = float(_cleared.iloc[-1]["매수가"])
                except Exception:
                    pass

            price_lines += 시작시_매수기준_요약(t, 현재가=px)

            if TOTAL_PROFIT_TARGET_ENABLE:
                try:
                    profit_lines += 총수익_텔레그램라인(t, px if px > 0 else 0.0)
                except Exception as e:
                    print(f"[시작 알림 총수익 조회 실패] {t} / {e}")

            try:
                balance_lines += 보유금_텔레그램라인(t)
            except Exception as e:
                print(f"[시작 알림 보유금 조회 실패] {t} / {e}")

        reserve_line = ""
        if EXTERNAL_RESERVE_ENABLE:
            _first_t = 종목코드목록[0] if 종목코드목록 else ""
            _first_px = _init_prices.get(_first_t, 0.0) if _first_t else 0.0
            _res_init, _res_meta = 외부전략_유보금_조회(
                Ticker=_first_t, 현재가=_first_px, allow_cache_fallback=True
            )
            if _res_init is not None:
                _mode_lbl = "대폭락 1.5x" if _res_meta.get("is_high_drop") else "일반 1.0x"
                reserve_line = (
                    f"🛡️ 떨사오팔 유보금 보호: `활성` (`{_mode_lbl}` | "
                    f"40일고점대비 `-{float(_res_meta.get('drop_pct', 0.0)):.1f}%` | "
                    f"`{float(_res_meta.get('base_invest', 0.0)):g}×{float(_res_meta.get('applied_multiplier', 1.0)):g}×{EXTERNAL_RESERVE_BUFFER_RATIO:g} = {_res_init:.2f} USDT`)\n"
                )
            else:
                reserve_line = (
                    f"🛡️ 떨사오팔 유보금 보호: `활성 (유보금 조회 대기: {_res_meta.get('error', '파일 확인중')})`\n"
                )
        else:
            reserve_line = "🛡️ 떨사오팔 유보금 보호: `비활성`\n"

        telegram_alert.SendMessage(
            f"🚀 *[비트겟 그리드봇 시작]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"⏱ 폴링 주기: `{POLL_INTERVAL}초`\n"
            f"📊 종목: `{', '.join(종목코드목록)}`\n"
            f"{trend_line}"
            f"{trail_line}"
            f"{cool_line}"
            f"{gap_line}"
            f"{offset_line}"
            f"{reserve_line}"
            f"🎯 총수익 목표: `{TOTAL_PROFIT_TARGET_USDT} USDT` / 후속 `{TOTAL_PROFIT_AFTER_LIQUIDATION}`"
            f"{' (활성)' if TOTAL_PROFIT_TARGET_ENABLE else ' (비활성)'}\n"
            f"{price_lines}"
            f"{profit_lines}"
            f"{balance_lines}"
            f"🕒 시간: `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"━━━━━━━━━━━━━━━"
        )
        time.sleep(1.0)
    except Exception as e:
        print(f"[시작 알림 실패] {e}")

    # 종목별 엑셀 파일 초기화 및 내부 상태 최초 동기화
    for Ticker in 종목코드목록:
        try:
            initialize_excel_file(trade_config[Ticker]["file_name"])
            봇_상태_동기화(Ticker)
        except Exception as e:
            print(f"[초기화/상태 동기화 실패] {Ticker} / {e}")

    last_heartbeat = time.time()
    consecutive_errors = 0
    loop_count = 0

    # ─── 메인 무한 루프 ───
    while not shutdown_requested:
        loop_start = time.time()
        loop_count += 1

        # --- 이번 폴링에서 조회한 가격을 보관 (출력용 재사용) ---
        # - 같은 가격을 매도/매수/출력 모두에 사용 → fetch_ticker 중복 호출 방지
        # ─────────────────────────────────────────────────────────
        가격_캐시: Dict[str, float] = {}

        try:
            for Ticker in 종목코드목록:
                if shutdown_requested:
                    break
                try:
                    # 루프당 fetch_ticker 1회만 호출 (매도/매수에 동일 가격 사용)
                    현재가 = 현재가조회(Ticker)
                    if 현재가 <= 0:
                        continue

                    가격_캐시[Ticker] = 현재가  # 출력용 캐시 저장

                    # --- 3-State Switching Engine (5일선 추세 라이딩 판정) ---
                    라이딩_중 = False
                    방금_꺾임 = False
                    if TREND_RIDING_ENABLE:
                        라이딩_중, 방금_꺾임 = 추세라이딩_상태체크(Ticker, 현재가)

                    # 원격 수동 매도 명령 비차단 폴링 요청 및 안전 실행 (라이딩 중 2초 / 평시 30초)
                    if sheet_logger is not None:
                        sheet_logger.request_command_poll(interval_sec=2.0 if 라이딩_중 else 30.0)
                    if 라이딩_수동매도_처리(Ticker, 현재가, 라이딩_중):
                        if OFFSET_RESCUE_ENABLE:
                            구제상계_청산실행(Ticker, 현재가, 라이딩_중=라이딩_중)
                        if not 총수익청산락_여부(Ticker):
                            공백복원_예약매수_감시(Ticker, 현재가)
                        continue

                    # 총 수익 모니터링 로그 (선택)
                    if (TOTAL_PROFIT_TARGET_ENABLE
                        and TOTAL_PROFIT_LOG_INTERVAL > 0
                        and loop_count % TOTAL_PROFIT_LOG_INTERVAL == 0):
                        try:
                            미실현_log, 누적실현_log, 총합_log, baseline_log, 사이클_log = 총수익_계산(Ticker, 현재가)
                            회차_log = 총수익_사이클회차_조회(Ticker)
                            락_표시 = " 🔒락" if 총수익청산락_여부(Ticker) else ""
                            모드_표시 = " [🚀라이딩]" if 라이딩_중 else ""
                            print(
                                f"💰 [총수익] {Ticker.split('/')[0]} | "
                                f"{회차_log}회차{모드_표시} | "
                                f"사이클={사이클_log:+.4f} "
                                f"(미실현={미실현_log:+.4f} + 누적={누적실현_log:+.4f} "
                                f"- baseline={baseline_log:+.4f}) "
                                f"총합={총합_log:+.4f} "
                                f"(목표 {TOTAL_PROFIT_TARGET_USDT}){락_표시}",
                                flush=True
                            )
                        except Exception as e:
                            print(f"[총수익 로그 실패] {e}")

                    if 라이딩_중:
                        # ── 상태 2: [추세 라이딩] ──
                        # TREND_RIDING_SELL_MODE에 따라 일부 매도 허용 여부 제어
                        매도발생 = False
                        구제상계발생 = False
                        if TREND_RIDING_SELL_MODE in ("PROFIT_RATIO", "STEP_LOCK", "STAGE1_ONLY", "ALL"):
                            # 이익 보존선 하회 시 방어 매도 허용
                            매도발생 = 매도실행(Ticker, 현재가, riding_mode=TREND_RIDING_SELL_MODE)
                            if OFFSET_RESCUE_ENABLE:
                                구제상계발생 = 구제상계_청산실행(Ticker, 현재가, 라이딩_중=True)
                        elif OFFSET_RESCUE_ENABLE and OFFSET_RESET_POOL_WHEN_NO_TARGET:
                            구제적립금_대상없음_자동초기화(Ticker, 현재가, reason="추세라이딩(OFF) 중 구제대상 0개")
                        # 매도 미발생 시 매수 유지 (하단 방어), 매도 발생 시에도 상승 중 공백 복원 예약 매수는 감시
                        if not 매도발생 and not 구제상계발생:
                            매수실행(Ticker, 현재가)
                        elif not 총수익청산락_여부(Ticker):
                            공백복원_예약매수_감시(Ticker, 현재가)
                    else:
                        # ── 상태 3 및 상태 1: [추세 꺾임 / 그리드 수비 모드] ──
                        # 1) 목표 순익 달성 검사 및 전량 청산 판단 (꺾임 직후 또는 정기 주기)
                        총수익_청산_발생 = False
                        if TOTAL_PROFIT_TARGET_ENABLE:
                            if 방금_꺾임 or (loop_count % TOTAL_PROFIT_CHECK_INTERVAL == 0):
                                총수익_청산_발생 = 총수익_체크_및_청산(Ticker, 현재가)
                                if 총수익_청산_발생:
                                    continue  # Flash Close 청산 완료 -> 이번 폴링 종료 (다음 사이클 준비)

                        # 2) 그리드 매도 실행 (추세 라이딩 방금 종료 시: 종료 시점 기준 +1.0% 이상 즉시 매도 / 미만 고점 초기화)
                        매도발생 = 매도실행(Ticker, 현재가, exit_riding=방금_꺾임)
                        구제상계발생 = False
                        if OFFSET_RESCUE_ENABLE:
                            구제상계발생 = 구제상계_청산실행(Ticker, 현재가, 라이딩_중=False)
                        if not 매도발생 and not 구제상계발생:
                            매수실행(Ticker, 현재가)
                        elif not 총수익청산락_여부(Ticker):
                            공백복원_예약매수_감시(Ticker, 현재가)
                except Exception as e:
                    print(f"[{Ticker} 처리 오류] {e}")

            # 한 사이클 정상 완료 → 에러 카운터 리셋
            consecutive_errors = 0

            # --- 실시간 현재가 콘솔/로그 출력 ---
            # - PRICE_LOG_INTERVAL 폴링마다 한 줄 출력 (기본 30초마다)
            # - 추가 API 호출 없이 가격_캐시 재사용 → rate limit 안전
            # - flush=True : 크론탭 리다이렉션 환경에서 tail -f 즉시 반영
            # - 출력 예: 📊 [09:23:42] 폴링#20 | Q=0.073180
            # ─────────────────────────────────────────────────────
            if loop_count % PRICE_LOG_INTERVAL == 0 and 가격_캐시:
                가격_표시 = " | ".join(
                    f"{t.split('/')[0]}={p:.{PRICE_LOG_DECIMALS}f}"
                    for t, p in 가격_캐시.items()
                )
                print(
                    f"📊 [{지금().strftime('%H:%M:%S')}] "
                    f"폴링#{loop_count} | {가격_표시}",
                    flush=True
                )

            # ── 생존 신호: 텔레그램 발송 없이 콘솔에만 기록 ──────────────
            #   생존 확인은 크론 워치독(1분마다 재기동)이 담당한다.
            #   봇이 죽으면 워치독이 되살리고, 그때 '시작 알림'이 한 번 나가므로
            #   그 알림 자체가 사망 신호 역할을 한다. (10분마다 오던 하트비트 제거)
            now = time.time()
            if now - last_heartbeat >= HEARTBEAT_INTERVAL:
                print(f"💓 [생존] 폴링 {loop_count}회 | "
                      f"{지금().strftime('%Y-%m-%d %H:%M:%S')}", flush=True)
                last_heartbeat = now

            # ── 일일 정산 (하루 1회) ────────────────────────────────
            try:
                일일정산_체크및실행()
            except Exception as e:
                print(f"[일일정산 체크 실패] {e}", flush=True)

        except ccxt.RateLimitExceeded as e:
            # API 호출 한도 초과 → 30초 대기
            print(f"[Rate Limit] {e} → {RATE_LIMIT_BACKOFF}초 대기")
            time.sleep(RATE_LIMIT_BACKOFF)
            continue

        except ccxt.NetworkError as e:
            # 네트워크 오류 → 지수 백오프
            consecutive_errors += 1
            backoff = min(ERROR_BACKOFF_BASE * (2 ** (consecutive_errors - 1)), ERROR_BACKOFF_MAX)
            print(f"[네트워크 오류 #{consecutive_errors}] {e} → {backoff}초 대기")
            time.sleep(backoff)
            continue

        except Exception as e:
            # 기타 예외 → 지수 백오프 + 3회 연속 실패 시 텔레그램 알림 (스팸 방지)
            consecutive_errors += 1
            backoff = min(ERROR_BACKOFF_BASE * (2 ** (consecutive_errors - 1)), ERROR_BACKOFF_MAX)
            print(f"[메인 루프 오류 #{consecutive_errors}] {e} → {backoff}초 대기")
            try:
                if consecutive_errors == 3:
                    telegram_alert.SendMessage(
                        f"⚠️ *[봇 연속 오류 3회]*\n"
                        f"오류: `{str(e)[:200]}`\n"
                        f"{backoff}초 후 재시도"
                    )
            except Exception:
                pass
            time.sleep(backoff)
            continue

        # ─── 폴링 주기 유지 (루프 처리 시간 보정) ───
        elapsed = time.time() - loop_start
        sleep_time = max(0, POLL_INTERVAL - elapsed)
        if sleep_time > 0:
            # sleep을 0.5초씩 쪼개서 종료 신호를 빠르게 감지
            sleep_step = 0.5
            slept = 0.0
            while slept < sleep_time and not shutdown_requested:
                time.sleep(min(sleep_step, sleep_time - slept))
                slept += sleep_step

    # ─── 종료 처리 ───
    print("✅ 안전 종료 완료")
    try:
        telegram_alert.SendMessage(
            f"⏹️ *[비트겟 그리드봇 종료]*\n"
            f"━━━━━━━━━━━━━━━\n"
            f"🔁 총 폴링: `{loop_count}회`\n"
            f"🕒 `{지금().strftime('%Y-%m-%d %H:%M:%S')}`\n"
            f"━━━━━━━━━━━━━━━"
        )
        time.sleep(2.0)  # 텔레그램 비동기 네트워크 패킷 전송 완료 대기 (프로세스 즉시 종료로 인한 유실 방지)
    except Exception as e:
        print(f"[종료 알림 실패] {e}")


if __name__ == "__main__":
    main_loop()
