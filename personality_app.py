"""
MBTI 16 型人格測驗 — Streamlit 介面
回答 24 題 → 算出你的人格類型 → 看完整解析（可選 AI 深度分析）

執行：streamlit run personality_app.py
"""

import streamlit as st

from personality_config import DIMENSIONS, QUESTIONS, TYPES, GROUP_COLORS
from personality import score_answers, ai_available, ai_deep_analysis

st.set_page_config(page_title='MBTI 人格測驗', page_icon='🧭', layout='centered')


# ── 初始化 state ──
if 'page' not in st.session_state:
    st.session_state.page = 'intro'   # intro → quiz → result
if 'answers' not in st.session_state:
    st.session_state.answers = {}
if 'ai_text' not in st.session_state:
    st.session_state.ai_text = ''


def go(page):
    st.session_state.page = page


def reset():
    st.session_state.answers = {}
    st.session_state.ai_text = ''
    st.session_state.page = 'intro'


# ────────────────────────────────────────────────────
# 首頁
# ────────────────────────────────────────────────────
if st.session_state.page == 'intro':
    st.title('🧭 MBTI 16 型人格測驗')
    st.markdown(
        '回答 **24 個生活情境問題**，了解你的人格類型——'
        '是運籌帷幄的 **ENTJ 指揮官**？還是激勵人心的 **ENFJ 主人公**？\n\n'
        '> 沒有標準答案，憑直覺選擇最貼近你的選項就好，大約 3 分鐘。'
    )

    # 16 型一覽
    with st.expander('👀 先看看 16 種人格', expanded=False):
        groups = {}
        for code, t in TYPES.items():
            groups.setdefault(t['group'], []).append((code, t))
        for group, items in groups.items():
            color = GROUP_COLORS.get(group, '#666')
            st.markdown(f"<h4 style='color:{color}'>{group}</h4>", unsafe_allow_html=True)
            for code, t in items:
                st.markdown(f"{t['emoji']} **{code}** ｜ {t['nickname']} — {t['tagline']}")

    st.divider()
    if st.button('🚀 開始測驗', type='primary', use_container_width=True):
        go('quiz')
        st.rerun()


# ────────────────────────────────────────────────────
# 測驗
# ────────────────────────────────────────────────────
elif st.session_state.page == 'quiz':
    st.title('📝 人格測驗')
    answered = len(st.session_state.answers)
    st.progress(answered / len(QUESTIONS),
                text=f'已完成 {answered} / {len(QUESTIONS)} 題')

    st.caption('憑第一直覺作答，沒有對錯之分。')
    st.divider()

    for i, q in enumerate(QUESTIONS):
        st.markdown(f'**Q{i+1}. {q["question"]}**')
        options = [f'A. {q["a"][0]}', f'B. {q["b"][0]}']

        prev = st.session_state.answers.get(i)
        index = None
        if prev == 'a':
            index = 0
        elif prev == 'b':
            index = 1

        choice = st.radio(
            label=f'q_{i}', options=options, index=index,
            key=f'radio_{i}', label_visibility='collapsed',
        )
        if choice == options[0]:
            st.session_state.answers[i] = 'a'
        elif choice == options[1]:
            st.session_state.answers[i] = 'b'
        st.markdown('')

    st.divider()
    remaining = len(QUESTIONS) - len(st.session_state.answers)
    col1, col2 = st.columns([1, 2])
    with col1:
        if st.button('↩️ 重來'):
            reset()
            st.rerun()
    with col2:
        if remaining > 0:
            st.button(f'還有 {remaining} 題未作答', disabled=True,
                      use_container_width=True)
        else:
            if st.button('✨ 看我的結果', type='primary', use_container_width=True):
                go('result')
                st.rerun()


# ────────────────────────────────────────────────────
# 結果
# ────────────────────────────────────────────────────
elif st.session_state.page == 'result':
    answers_list = [st.session_state.answers.get(i) for i in range(len(QUESTIONS))]
    result = score_answers(answers_list)
    code = result['type']
    t = TYPES[code]
    color = GROUP_COLORS.get(t['group'], '#666')

    st.markdown(
        f"<div style='text-align:center'>"
        f"<div style='font-size:64px'>{t['emoji']}</div>"
        f"<h1 style='color:{color};margin:0'>{code}</h1>"
        f"<h3 style='margin-top:4px'>{t['nickname']}</h3>"
        f"<p style='color:#888'>{t['group']}</p>"
        f"</div>",
        unsafe_allow_html=True,
    )
    st.info(t['tagline'])

    # 四維度強度
    st.subheader('📊 你的四個維度')
    for dim, info in DIMENSIONS.items():
        letter, pct = result['percentages'][dim]
        left_l, left_name, _ = info['left']
        right_l, right_name, _ = info['right']
        chosen_name = left_name if letter == left_l else right_name
        st.markdown(f'**{info["name"]}：{chosen_name}** — 傾向 {pct}%')
        st.progress(pct / 100)

    st.divider()

    # 性格描述
    st.subheader('🧬 性格解析')
    st.write(t['desc'])

    col1, col2 = st.columns(2)
    with col1:
        st.markdown('#### ✅ 你的優勢')
        for s in t['strengths']:
            st.markdown(f'- {s}')
    with col2:
        st.markdown('#### ⚠️ 可留意之處')
        for w in t['weaknesses']:
            st.markdown(f'- {w}')

    st.markdown('#### 💼 適合的職業方向')
    st.markdown('　'.join(f'`{c}`' for c in t['careers']))

    st.markdown('#### 🤝 最速配類型')
    st.markdown(f'{t["match"]}')

    st.markdown('#### 🌟 同類型名人')
    st.markdown('、'.join(t['famous']))

    st.divider()

    # AI 深度分析（選配）
    st.subheader('🤖 AI 個人化深度分析')
    if ai_available():
        name = st.text_input('（可選）輸入你的名字，讓分析更貼近你', '')
        if st.button('產生我的專屬分析', type='primary'):
            with st.spinner('AI 正在為你撰寫專屬解析…'):
                try:
                    st.session_state.ai_text = ai_deep_analysis(
                        code, result['percentages'], t['nickname'], name)
                except Exception as e:
                    st.session_state.ai_text = ''
                    st.error(f'分析失敗：{e}')
        if st.session_state.ai_text:
            st.markdown(st.session_state.ai_text)
    else:
        st.caption('💡 設定 `QWEN_API_KEY`（Streamlit secrets 或 .env）後，'
                   '即可解鎖 AI 為你量身打造的深度分析。')

    st.divider()
    col1, col2 = st.columns(2)
    with col1:
        if st.button('🔁 重新測驗', use_container_width=True):
            reset()
            st.rerun()
    with col2:
        if st.button('📝 回去改答案', use_container_width=True):
            go('quiz')
            st.rerun()
