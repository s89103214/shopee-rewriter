"""
MBTI 16 型人格測驗 — 核心邏輯
計分（四維度二分法）+ 選配的 AI 深度分析（沿用專案既有的 Qwen API）
"""

import os
from personality_config import DIMENSIONS, QUESTIONS, TYPES


# ── 計分 ──────────────────────────────────────────────

def score_answers(answers: list) -> dict:
    """
    根據作答結果計算人格類型。

    answers: 長度與 QUESTIONS 相同的清單，每個元素是 'a' 或 'b'
    回傳 dict：
        type        16 型代碼，例如 'ENTJ'
        letters     四個字母清單
        scores      每個字母的得票數，例如 {'E':4,'I':2,...}
        percentages 每個維度偏好強度（0~100），例如 {'EI':('E',67), ...}
    """
    scores = {}
    for q, ans in zip(QUESTIONS, answers):
        if ans not in ('a', 'b'):
            continue
        letter = q[ans][1]
        scores[letter] = scores.get(letter, 0) + 1

    letters = []
    percentages = {}
    for dim, info in DIMENSIONS.items():
        left_letter = info['left'][0]
        right_letter = info['right'][0]
        left = scores.get(left_letter, 0)
        right = scores.get(right_letter, 0)
        total = left + right

        # 平手時，預設偏向第一個字母（E/S/T/J），維持結果穩定
        if left >= right:
            chosen = left_letter
            pct = round(left / total * 100) if total else 50
        else:
            chosen = right_letter
            pct = round(right / total * 100) if total else 50

        letters.append(chosen)
        percentages[dim] = (chosen, pct)

    return {
        'type': ''.join(letters),
        'letters': letters,
        'scores': scores,
        'percentages': percentages,
    }


# ── AI 深度分析（選配）─────────────────────────────────

def _get_api_key():
    """取得 Qwen API Key：優先 Streamlit secrets，其次 .env"""
    try:
        import streamlit as st
        key = st.secrets.get('QWEN_API_KEY')
        if key:
            return key
    except Exception:
        pass
    try:
        from dotenv import load_dotenv
        load_dotenv()
    except Exception:
        pass
    return os.getenv('QWEN_API_KEY')


def ai_available() -> bool:
    """是否有設定 API Key（決定要不要顯示 AI 分析按鈕）"""
    return bool(_get_api_key())


def ai_deep_analysis(type_code: str, percentages: dict, nickname: str = '',
                     name: str = '') -> str:
    """
    呼叫 Qwen 產生個人化深度分析。
    沒有 API Key 時回傳空字串，由介面決定要不要呼叫。
    """
    api_key = _get_api_key()
    if not api_key:
        return ''

    from openai import OpenAI
    client = OpenAI(
        api_key=api_key,
        base_url='https://dashscope-intl.aliyuncs.com/compatible-mode/v1'
    )

    # 把維度強度整理成文字，讓分析更貼合個人
    dim_lines = []
    for dim, (letter, pct) in percentages.items():
        info = DIMENSIONS[dim]
        label = info['left'][1] if letter == info['left'][0] else info['right'][1]
        dim_lines.append(f'{info["name"]}：{label}（傾向強度 {pct}%）')
    dim_text = '\n'.join(dim_lines)

    who = f'這位使用者{("（" + name + "）") if name else ""}'

    prompt = f"""你是專業又溫暖的 MBTI 人格分析師。請用繁體中文（台灣用語）為使用者寫一段個人化的人格解析。

{who}的測驗結果是 **{type_code}（{nickname}）**。
各維度傾向如下：
{dim_text}

請依下列結構撰寫，語氣親切、具體、像在跟本人對話，避免空泛：
1. 【你是這樣的人】用 3~4 句描繪這個類型的核心特質。
2. 【你的天賦】條列 3 點優勢，每點一句說明。
3. 【可以留意的地方】條列 3 點成長建議，語氣正向不批判。
4. 【適合的舞台】2~3 句說明適合的工作型態或環境。
5. 【一句送給你的話】一句溫暖有力量的勉勵。

請直接輸出分析內容，使用 Markdown 標題與條列，不要重複題目敘述。"""

    response = client.chat.completions.create(
        model='qwen-plus',
        max_tokens=1200,
        messages=[{'role': 'user', 'content': prompt}],
    )
    return response.choices[0].message.content.strip()


def type_compatibility(type_code: str) -> dict:
    """回傳某型人格的完整資料（找不到時回傳空 dict）"""
    return TYPES.get(type_code, {})
