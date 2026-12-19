"""
dart_utils.py — 파이프라인이 쓰는 공통 유틸리티

· parquet 캐시: cached_fetch()로 임의의 수집 함수 결과를 저장·재사용
  (재실행 시 네트워크 요청 없이 로딩, 중단 후 이어받기의 기반)
· KRX(pykrx) 조회: 수정주가 OHLCV, 밸류지표(PER/PBR/EPS/BPS/DIV/DPS)
  KRX는 2025.12부터 회원 로그인이 필요해 KRX_ID/KRX_PW 환경변수가 있어야 함
  (없으면 None을 돌려주고, 파이프라인은 주가 관련 시트만 빼고 계속 진행)
"""

import hashlib
import json
import logging
import os

import pandas as pd

logger = logging.getLogger(__name__)

__all__ = ['cached_fetch', 'save_df_parquet', 'load_df_parquet', 'df_content_hash',
           'get_adjusted_ohlcv_krx', 'get_fundamental_krx']


# ──────────────────────────────────────────────────────────────────────────
# parquet 캐시
# ──────────────────────────────────────────────────────────────────────────
def df_content_hash(df):
    """DataFrame 내용의 md5. 문자열로 정규화해 dtype 차이에는 둔감하고 값 변화에는 민감."""
    b = pd.util.hash_pandas_object(df.fillna('').astype(str), index=True).values
    return hashlib.md5(b.tobytes()).hexdigest()


def save_df_parquet(df, cache_dir, key, extra_meta=None):
    """df를 {key}.parquet로 저장하고 {key}.meta.json(행 수·해시·저장 시각)을 함께 기록.

    임시 파일에 쓴 뒤 os.replace로 바꿔 넣어, 쓰는 도중 중단돼도 깨진 캐시가 남지 않는다.
    반환: (parquet 경로, meta dict)
    """
    os.makedirs(cache_dir, exist_ok=True)
    pq_path = os.path.join(cache_dir, key + '.parquet')
    meta_path = os.path.join(cache_dir, key + '.meta.json')
    tmp = pq_path + '.tmp'
    df.to_parquet(tmp, engine='pyarrow', index=False)     # 원본 그대로 저장 (형변환 없음)
    os.replace(tmp, pq_path)
    meta = {'key': key, 'rows': len(df), 'hash': df_content_hash(df),
            'saved_at': pd.Timestamp.now().isoformat()}
    if extra_meta:
        meta.update(extra_meta)
    with open(meta_path, 'w', encoding='utf-8') as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)
    return pq_path, meta


def load_df_parquet(cache_dir, key):
    """캐시가 있으면 (df, meta), 없으면 (None, None). 메타 파일이 없어도 df는 돌려준다."""
    pq_path = os.path.join(cache_dir, key + '.parquet')
    meta_path = os.path.join(cache_dir, key + '.meta.json')
    if not os.path.exists(pq_path):
        return None, None
    df = pd.read_parquet(pq_path, engine='pyarrow')
    meta = None
    if os.path.exists(meta_path):
        with open(meta_path, encoding='utf-8') as f:
            meta = json.load(f)
    return df, meta


def cached_fetch(fetch_fn, cache_dir, key, use_cache=True, validate_fn=None):
    """수집 함수의 결과를 parquet로 캐시하는 범용 래퍼.

    fetch_fn    : 인자 없이 호출해 DataFrame(또는 None)을 돌려주는 함수
                  예) lambda: get_adjusted_ohlcv_krx('005930', '20230101', '20251231')
    use_cache   : True면 캐시가 있을 때 그대로 사용, 없을 때 받아서 저장.
                  False면 항상 새로 받고 저장하지 않음 (강제 갱신·벤치마크용)
    validate_fn : (df, meta) -> bool. False면 캐시를 오래된 것으로 보고 새로 받아 갱신.
                  새로 받기에 실패하면 기존 캐시를 유지한다.

    반환: (DataFrame 또는 None, {'source': 'warm'|'cold'|'refreshed'|'miss', 'hit': bool})
    결과가 None(데이터 없음·실패)이면 저장하지 않으므로, 다음 실행 때 다시 시도한다.
    """
    if use_cache:
        cached, meta = load_df_parquet(cache_dir, key)
        if cached is not None:
            if validate_fn is None or validate_fn(cached, meta):
                return cached, {'source': 'warm', 'hit': True}
            fresh = fetch_fn()
            if fresh is None:
                return cached, {'source': 'warm', 'hit': True}
            save_df_parquet(fresh, cache_dir, key, extra_meta={'source': 'refresh'})
            return fresh, {'source': 'refreshed', 'hit': False}
    fresh = fetch_fn()
    if fresh is None:
        return None, {'source': 'miss', 'hit': False}
    if use_cache:
        save_df_parquet(fresh, cache_dir, key, extra_meta={'source': 'cold'})
    return fresh, {'source': 'cold', 'hit': False}


# ──────────────────────────────────────────────────────────────────────────
# KRX (pykrx)
# ──────────────────────────────────────────────────────────────────────────
def _ensure_krx_login():
    """KRX_ID/KRX_PW 환경변수가 있으면 True. (API.env.local을 먼저 load_dotenv 해 둘 것)"""
    if not os.getenv('KRX_ID') or not os.getenv('KRX_PW'):
        logger.error("KRX_ID/KRX_PW 환경변수 없음 — API.env.local 확인")
        return False
    return True


def get_adjusted_ohlcv_krx(stock_code, begin_date, end_date):
    """수정주가 OHLCV (액면분할·병합 반영). 날짜는 'YYYYMMDD'.

    반환: DataFrame(basDt, 시가, 고가, 저가, 종가, 거래량, …, 종목코드) 또는 None
    """
    if not _ensure_krx_login():
        return None
    try:
        from pykrx import stock
        df = stock.get_market_ohlcv(begin_date, end_date, stock_code, adjusted=True)
        if df is None or df.empty:
            logger.warning(f"{stock_code} 수정주가 없음 ({begin_date}~{end_date})")
            return None
        df = df.reset_index().rename(columns={'날짜': 'basDt'})
        df['basDt'] = pd.to_datetime(df['basDt'])
        df['종목코드'] = str(stock_code).zfill(6)
        return df.sort_values('basDt').reset_index(drop=True)
    except Exception as e:
        logger.error(f"{stock_code} 수정주가 조회 실패: {e}")
        return None


def get_fundamental_krx(begin_date, end_date=None, stock_code=None):
    """KRX 밸류지표(PER/PBR/EPS/BPS/DIV/DPS).

    stock_code가 없으면 begin_date 하루의 전 종목 스냅샷,
    있으면 그 종목의 begin_date~end_date 일별 시계열.
    반환: DataFrame 또는 None
    """
    if not _ensure_krx_login():
        return None
    try:
        from pykrx import stock
        if stock_code is None:
            df = stock.get_market_fundamental(begin_date)
            if df is None or df.empty:
                logger.warning(f"밸류지표 전 종목 없음 ({begin_date})")
                return None
            df = df.reset_index().rename(columns={'티커': '종목코드'})
            df['종목코드'] = df['종목코드'].astype(str).str.zfill(6)
            return df
        df = stock.get_market_fundamental(begin_date, end_date, stock_code)
        if df is None or df.empty:
            logger.warning(f"{stock_code} 밸류지표 없음 ({begin_date}~{end_date})")
            return None
        df = df.reset_index().rename(columns={'날짜': 'basDt'})
        df['basDt'] = pd.to_datetime(df['basDt'])
        df['종목코드'] = str(stock_code).zfill(6)
        return df.sort_values('basDt').reset_index(drop=True)
    except Exception as e:
        logger.error(f"밸류지표 조회 실패: {e}")
        return None
