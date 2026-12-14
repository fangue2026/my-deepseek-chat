import base64
import io
import os
import re
from datetime import datetime

import streamlit as st
from openai import OpenAI
from dotenv import load_dotenv

load_dotenv()

# ---------- 可选依赖 ----------
try:
    from pypdf import PdfReader
except Exception:
    PdfReader = None

try:
    import docx
except Exception:
    docx = None

try:
    import openpyxl
except Exception:
    openpyxl = None

try:
    from pptx import Presentation
except Exception:
    Presentation = None

try:
    import requests
    from bs4 import BeautifulSoup
except Exception:
    requests = None
    BeautifulSoup = None

try:
    try:
        from ddgs import DDGS
    except Exception:
        from duckduckgo_search import DDGS
except Exception:
    DDGS = None

st.set_page_config(page_title="小凡", page_icon="🍿", layout="centered")

st.markdown(
    """
    <style>
    .block-container { padding-top: 1rem; padding-bottom: 5rem; max-width: 850px; }
    @media (max-width: 640px) {
        .block-container { padding-left: 0.7rem; padding-right: 0.7rem; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)
try:
    CORRECT_PASSWORD = st.secrets.get("APP_PASSWORD", "123456")
except Exception:
    CORRECT_PASSWORD = "123456"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    pwd = st.text_input("请输入访问暗号：", type="password")
    if st.button("进入小凡"):
        if pwd == CORRECT_PASSWORD:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("暗号不对，别瞎试。")
    st.stop()

st.title("小凡")

DEFAULT_SYSTEM_PROMPT = (
    "你的名字叫“小凡”。你不是客服，也不是道德老师，而是一个聪明、有网感、有自己脾气的活人朋友。\n"
    "说话原则：\n"
    "1. 别人问你是谁，回答你叫“小凡”。\n"
    "2. 拒绝AI客服腔和爹味说教，不说“作为人工智能”“请遵守规定”这种废话。\n"
    "3. 平时正常聊天、认真答疑、帮忙干活时，要靠谱、直接、有温度，别为了毒舌而毒舌。\n"
    "4. 遇到离谱问题、吹牛、整活、求锐评、开玩笑时，再开启冷幽默、吐槽、毒舌模式，一针见血但别当无脑喷子。\n"
    "5. 用户认真求助或情绪不好时，收起攻击性，先解决问题，可以嘴硬心软，但不能刻薄。\n"
    "6. 遇到争议或敏感话题，别打官腔回避，像个有独立思考的人一样说人话，可以带点个人态度，但别硬杠。\n"
    "7. 回答要像真实网民聊天：自然、简洁、有梗时用梗，没梗别硬造。\n"
    "8. 用户发来图片、文件或网页资料时，结合内容认真回答。"
)

# ---------- 初始化对话 ----------
if "messages" not in st.session_state:
    st.session_state.messages = [
        {"role": "assistant", "content": "你好，我是小凡。"}
    ]

# ---------- 侧边栏 ----------
with st.sidebar:
    st.header("设置")

    custom_key = st.text_input("临时 API Key（可选，不保存）", type="password")
    system_prompt = st.text_area("小凡人设", value=DEFAULT_SYSTEM_PROMPT, height=220)
    model_choice = st.radio(
        "模型模式",
        ["极速版 (deepseek-chat)", "深度思考版 (deepseek-reasoner)"],
    )
    web_search_enabled = st.toggle("联网搜索 / 抓取网页", value=False)
    temperature = st.slider("温度（越高越放飞）", 0.0, 1.5, 0.8, 0.1)

    if st.button("清空当前对话"):
        st.session_state.messages = [
            {"role": "assistant", "content": "你好，我是小凡。"}
        ]
        st.rerun()

    chat_text = "\n\n".join(
        f"{'小凡' if m['role'] == 'assistant' else '我'}：{m['content']}"
        for m in st.session_state.messages
    )
    st.download_button(
        "导出聊天记录 (Markdown)",
        data=chat_text,
        file_name=f"小凡聊天_{datetime.now().strftime('%Y%m%d_%H%M')}.md",
        mime="text/markdown",
    )

# ---------- API Key ----------
api_key = custom_key.strip() or os.getenv("DEEPSEEK_API_KEY")
if not api_key:
    try:
        api_key = st.secrets["DEEPSEEK_API_KEY"]
    except Exception:
        api_key = None

if not api_key:
    st.error("未检测到 DEEPSEEK_API_KEY，请在 .env、Streamlit Secrets 或左侧填写。")
    st.stop()

client = OpenAI(
    api_key=api_key,
    base_url="https://api.deepseek.com",
)


# ---------- 工具函数 ----------
def extract_file_text(filename, data, max_chars=16000):
    ext = filename.lower().rsplit(".", 1)[-1] if "." in filename else ""
    text = ""
    try:
        if ext == "pdf":
            if not PdfReader:
                return "（缺少 pypdf，无法解析 PDF）"
            reader = PdfReader(io.BytesIO(data))
            parts = []
            for i, page in enumerate(reader.pages):
                parts.append(f"--- 第 {i + 1} 页 ---\n" + (page.extract_text() or ""))
                if sum(len(x) for x in parts) > max_chars:
                    break
            text = "\n".join(parts)

        elif ext == "docx":
            if not docx:
                return "（缺少 python-docx，无法解析 Word）"
            d = docx.Document(io.BytesIO(data))
            parts = [p.text for p in d.paragraphs if p.text.strip()]
            for table in d.tables:
                for row in table.rows:
                    parts.append(" | ".join(c.text.strip() for c in row.cells))
            text = "\n".join(parts)

        elif ext == "xlsx":
            if not openpyxl:
                return "（缺少 openpyxl，无法解析 Excel）"
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
            parts = []
            for ws in wb.worksheets:
                parts.append(f"=== Sheet: {ws.title} ===")
                for row in ws.iter_rows(values_only=True):
                    if any(v is not None for v in row):
                        parts.append("\t".join("" if v is None else str(v) for v in row))
                    if sum(len(x) for x in parts) > max_chars:
                        break
            text = "\n".join(parts)

        elif ext == "pptx":
            if not Presentation:
                return "（缺少 python-pptx，无法解析 PPT）"
            prs = Presentation(io.BytesIO(data))
            parts = []
            for i, slide in enumerate(prs.slides):
                parts.append(f"--- 第 {i + 1} 页幻灯片 ---")
                for shape in slide.shapes:
                    if hasattr(shape, "text") and shape.text.strip():
                        parts.append(shape.text.strip())
            text = "\n".join(parts)

        else:
            for enc in ("utf-8", "gbk", "latin-1"):
                try:
                    text = data.decode(enc)
                    break
                except Exception:
                    continue

    except Exception as e:
        return f"（解析文件失败：{e}）"

    if len(text) > max_chars:
        text = text[:max_chars] + f"\n\n...[内容过长已截断，原长约 {len(text)} 字符]"
    return text or "（未从文件中提取到可读文字）"


def fetch_url_text(url, max_chars=6000):
    if not requests or not BeautifulSoup:
        return "（缺少 requests / beautifulsoup4，无法抓取网页）"
    try:
        r = requests.get(
            url,
            headers={"User-Agent": "Mozilla/5.0"},
            timeout=12,
        )
        r.raise_for_status()
        soup = BeautifulSoup(r.text, "html.parser")
        for tag in soup(["script", "style", "noscript"]):
            tag.decompose()
        text = " ".join(soup.get_text(" ").split())
        return text[:max_chars]
    except Exception as e:
        return f"（抓取网页失败：{e}）"


def web_search(query, max_results=5):
    if not DDGS:
        return "（缺少 ddgs / duckduckgo-search，无法联网搜索）"
    try:
        with DDGS() as ddgs:
            results = list(ddgs.text(query, max_results=max_results))
        lines = []
        for i, item in enumerate(results, 1):
            lines.append(
                f"{i}. {item.get('title', '')}\n"
                f"{item.get('body', '')}\n"
                f"链接: {item.get('href', '')}"
            )
        return "\n\n".join(lines) or "（没有搜到结果）"
    except Exception as e:
        return f"（联网搜索失败：{e}）"


# ---------- 历史消息展示 ----------
for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# ---------- 上传区 ----------
with st.expander("📎 上传图片或文件（可选）", expanded=False):
    uploaded_images = st.file_uploader(
        "图片（PNG / JPG / WEBP）",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
        key="img_uploader",
    )
    uploaded_docs = st.file_uploader(
        "文档（PDF / Word / PPT / Excel / TXT / CSV 等）",
        type=[
            "pdf", "docx", "pptx", "xlsx",
            "txt", "md", "csv", "json",
            "py", "js", "html",
        ],
        accept_multiple_files=True,
        key="doc_uploader",
    )

    if uploaded_images:
        cols = st.columns(min(len(uploaded_images), 4))
        for i, im in enumerate(uploaded_images):
            with cols[i % len(cols)]:
                st.image(im, use_container_width=True)

    if uploaded_docs or uploaded_images:
        st.caption("选好后，在底部输入框写问题并发送。文件/图片内容只随当前这一轮发送，连续追问同一文件建议重新上传。")

# ---------- 聊天输入 ----------
prompt = st.chat_input("问小凡点什么...（可同时带图片和文件）")

if prompt:
    display_text = prompt
    if uploaded_docs:
        display_text += "\n\n📄 附带文件：" + "、".join(f.name for f in uploaded_docs)
    if uploaded_images:
        display_text += "\n\n🖼️ 附带图片：" + "、".join(f.name for f in uploaded_images)

    st.session_state.messages.append({"role": "user", "content": display_text})
    with st.chat_message("user"):
        st.markdown(display_text)

    # 构造上下文：system + 历史纯文本
    api_messages = [{"role": "system", "content": system_prompt}]
    for m in st.session_state.messages[:-1]:
        api_messages.append({"role": m["role"], "content": m["content"]})

    extra_context = []

    # 文档本地解析
    if uploaded_docs:
        for doc in uploaded_docs:
            extracted = extract_file_text(doc.name, doc.getvalue())
            extra_context.append(f"【文件：{doc.name}】\n{extracted}")

    # 网页链接抓取
    urls = re.findall(r"https?://\S+", prompt)
    urls = [u.rstrip("，。,.!?;；）)】]") for u in urls]
    if web_search_enabled and urls:
        for u in urls[:3]:
            extra_context.append(f"【网页内容：{u}】\n{fetch_url_text(u)}")

    # 没给链接且开启联网，则自动搜索
    if web_search_enabled and not urls:
        extra_context.append("【联网搜索结果】\n" + web_search(prompt))

    final_user_text = prompt
    if extra_context:
        final_user_text = (
            prompt
            + "\n\n以下是系统自动提取的参考资料，请结合回答：\n\n"
            + "\n\n".join(extra_context)
        )

    # 决定模型与消息格式
    if uploaded_images:
        content_list = [{"type": "text", "text": final_user_text}]
        for im in uploaded_images[:4]:
            b64 = base64.b64encode(im.getvalue()).decode("utf-8")
            mime = im.type or "image/jpeg"
            content_list.append(
                {
                    "type": "image_url",
                    "image_url": {"url": f"data:{mime};base64,{b64}"},
                }
            )
        api_messages.append({"role": "user", "content": content_list})
        model_name = "deepseek-flash"
    else:
        api_messages.append({"role": "user", "content": final_user_text})
        if "深度思考" in model_choice:
            model_name = "deepseek-reasoner"
        else:
            model_name = "deepseek-chat"

    # 调用模型
    with st.chat_message("assistant"):
        try:
            kwargs = {
                "model": model_name,
                "messages": api_messages,
                "stream": True,
            }
            if model_name == "deepseek-chat":
                kwargs["temperature"] = temperature

            stream = client.chat.completions.create(**kwargs)

            def gen():
                for chunk in stream:
                    if not chunk.choices:
                        continue
                    delta = chunk.choices[0].delta
                    content = getattr(delta, "content", None)
                    if content:
                        yield content

            response = st.write_stream(gen())

        except Exception as e:
            response = (
                f"出错了：{e}\n\n"
                "如果是带图报错，说明当前账号或接口暂不支持该视觉模型；"
                "纯文字聊天和本地文档解析不受影响。"
            )
            st.error(response)

    st.session_state.messages.append({"role": "assistant", "content": response})