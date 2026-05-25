"""
Yahoo 購物中心 API 整合 — 主流程客戶端
策略：API 為主、飛鼠為輔；員工碰介面，程式碰 API
覆蓋四大核心：抓訂單、改庫存、改價格、商品上下架（外加更新標題）

設定（Streamlit secrets 或環境變數）：
  YAHOO_API_BASE_URL  Yahoo Open API 根網址（依商店帳號取得）
  YAHOO_API_KEY       Yahoo 開放平台 API Key
  YAHOO_STORE_ID      你的商店代號

備註：實際端點路徑依 Yahoo 官方文件填入。本檔提供統一的呼叫介面，
之後切換正式 / 沙箱環境只要改 base url 即可。
"""

import os
from dataclasses import dataclass
from typing import Any

import requests


def _get_secret(key: str, default: str = '') -> str:
    try:
        import streamlit as st
        val = st.secrets.get(key)
        if val:
            return val
    except Exception:
        pass
    try:
        from dotenv import load_dotenv
        load_dotenv()
    except Exception:
        pass
    return os.getenv(key, default)


@dataclass
class YahooConfig:
    base_url: str
    api_key: str
    store_id: str
    timeout: int = 15

    @classmethod
    def from_env(cls) -> 'YahooConfig':
        return cls(
            base_url=_get_secret('YAHOO_API_BASE_URL').rstrip('/'),
            api_key=_get_secret('YAHOO_API_KEY'),
            store_id=_get_secret('YAHOO_STORE_ID'),
        )

    def is_ready(self) -> bool:
        return bool(self.base_url and self.api_key and self.store_id)


class YahooAPIError(RuntimeError):
    pass


class YahooClient:
    """Yahoo 購物中心 API 主流程客戶端。

    全部請求走 HTTPS，token 走 header；錯誤一律轉成 YahooAPIError，
    上層只要 try/except 一種例外即可。
    """

    def __init__(self, config: YahooConfig | None = None):
        self.config = config or YahooConfig.from_env()
        if not self.config.is_ready():
            raise YahooAPIError(
                '缺少 Yahoo API 設定：請在 Streamlit secrets 或 .env 設定 '
                'YAHOO_API_BASE_URL、YAHOO_API_KEY、YAHOO_STORE_ID'
            )

    def _headers(self) -> dict:
        return {
            'Authorization': f'Bearer {self.config.api_key}',
            'X-Store-Id': self.config.store_id,
            'Content-Type': 'application/json',
            'Accept': 'application/json',
        }

    def _request(self, method: str, path: str, **kwargs) -> Any:
        url = f'{self.config.base_url}{path}'
        try:
            r = requests.request(
                method, url,
                headers=self._headers(),
                timeout=self.config.timeout,
                **kwargs,
            )
        except requests.RequestException as e:
            raise YahooAPIError(f'網路錯誤：{e}') from e

        if r.status_code >= 400:
            raise YahooAPIError(f'HTTP {r.status_code}：{r.text[:300]}')

        if not r.text:
            return None
        try:
            return r.json()
        except ValueError:
            raise YahooAPIError(f'回應不是 JSON：{r.text[:300]}')

    # ── 四大主流程 ─────────────────────────────────────

    def list_orders(self, start_date: str, end_date: str,
                    status: str | None = None, page: int = 1,
                    page_size: int = 50) -> list[dict]:
        """抓訂單。日期格式 YYYY-MM-DD。"""
        params = {
            'start_date': start_date,
            'end_date': end_date,
            'page': page,
            'page_size': page_size,
        }
        if status:
            params['status'] = status
        data = self._request('GET', '/orders', params=params)
        return data.get('orders', []) if isinstance(data, dict) else (data or [])

    def update_inventory(self, sku: str, quantity: int) -> dict:
        """改庫存。"""
        if quantity < 0:
            raise YahooAPIError('庫存數量不可小於 0')
        return self._request('PATCH', f'/products/{sku}/inventory',
                             json={'quantity': quantity})

    def update_price(self, sku: str, price: int,
                      special_price: int | None = None) -> dict:
        """改價格。price 為原價，special_price 為特價（可選）。"""
        if price <= 0:
            raise YahooAPIError('價格必須大於 0')
        payload: dict = {'price': price}
        if special_price is not None:
            payload['special_price'] = special_price
        return self._request('PATCH', f'/products/{sku}/price', json=payload)

    def set_listing_status(self, sku: str, online: bool) -> dict:
        """商品上下架。online=True 為上架，False 為下架。"""
        return self._request('PATCH', f'/products/{sku}/status',
                             json={'status': 'online' if online else 'offline'})

    # ── 輔助：更新標題（給標題改寫工具用） ─────────────

    def update_title(self, sku: str, new_title: str) -> dict:
        """把改寫好的標題寫回 Yahoo 商品。"""
        if not new_title.strip():
            raise YahooAPIError('新標題不可為空')
        return self._request('PATCH', f'/products/{sku}',
                             json={'title': new_title})

    def bulk_update_titles(self, items: list[dict]) -> list[dict]:
        """批次更新標題；逐筆呼叫，回傳每筆結果。
        items: [{'sku': 'xxx', 'new_title': 'xxx'}, ...]
        """
        results = []
        for it in items:
            sku = it.get('sku', '')
            title = it.get('new_title', '')
            try:
                self.update_title(sku, title)
                results.append({'sku': sku, 'ok': True})
            except YahooAPIError as e:
                results.append({'sku': sku, 'ok': False, 'error': str(e)})
        return results
