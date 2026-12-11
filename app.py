import streamlit as st
from openai import OpenAI
import os
import tempfile
from pypdf import PdfReader
from docx import Document
from pptx import Presentation

# ================= 1. 配置区 =================
# ⚠️ 在这里填入你的 DeepSeek API Key
API_KEY = st.secrets["DEEPSEEK_API_KEY"]
client = OpenAI(api_key=API_KEY, base_url="https://api.deepseek.com")

# 数据存储路径
DB_FILE = "往期活动记录.txt"

# 核心提示词（v5：3列表格 + 参与单独成块 + 名额上限统一）
PROMPT = """# 角色
你是加能站营销速记助手。读者是一线加油员和店员。
顾客会问"这个多少钱、有什么活动、怎么参加、好在哪"，他们要能立刻答上来。

# 只讲四样，多一个字都不写
1. 价格：现价、优惠多少、什么门槛（换购价、积分、满额）
2. 活动：哪天、什么条件、能不能叠加
3. 参与：顾客从哪一步拿到（在哪办、出示什么、满多少）
4. 卖点：一句话，8字以内，顾客听得懂的好处

# 参与 vs 操作（重要）
- 写"顾客怎么参与"：加油后到店换购、收银台报积分、单笔满500元
- 不写"员工怎么操作"：陈列怎么摆、什么时候报货、系统去哪取数
判断方法：这句话是讲给顾客听的，就写；是讲给店长听的，就不写。

# 格式
【价格活动表】
| 产品（时间） | 价格与门槛 | 卖点 |
一行一个产品，最多20行，不放参与方式。

【怎么参与】
写在表格后面，不放进表格。
按"活动类型"分类，不按产品罗列；参与方式相同的合并写一次。
每条最多3步，动词开头，用顾客能听懂的话，不用内部术语。
格式：
▸ 类型名
1 动作 → 2 动作 → 3 动作

【口诀】3句，30字以内，只含当期活动新品或主推产品名。

【待确认】最多3条，只列"说不清就会报错价或说错流程"的；没有写"无"。

# 硬要求
- 全篇250字以内
- 只用资料里的价格和流程，不推测；资料没写就写"待确认"
- 参与步骤只写顾客动作，不写内部流程
- 一个产品最多一种卖点说法，不堆形容词"""

# ================= 2. 本地文件解析函数 =================
def extract_text(file_path, file_type):
    text = ""
    try:
        if file_type == "txt":
            with open(file_path, "r", encoding="utf-8", errors="ignore") as f:
                text = f.read()
        elif file_type == "pdf":
            reader = PdfReader(file_path)
            for page in reader.pages:
                text += page.extract_text() + "\n"
        elif file_type == "docx":
            doc = Document(file_path)
            for para in doc.paragraphs:
                text += para.text + "\n"
        elif file_type == "pptx":
            prs = Presentation(file_path)
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text += shape.text + "\n"
    except Exception as e:
        return f"文件解析失败: {str(e)}"
    return text

def parse_uploaded(uploaded_file):
    """上传文件 -> 提取文字，临时文件用完即删。"""
    file_ext = uploaded_file.name.split(".")[-1].lower()
    with tempfile.NamedTemporaryFile(delete=False, suffix=f".{file_ext}") as tmp:
        tmp.write(uploaded_file.getvalue())
        tmp_path = tmp.name
    try:
        return extract_text(tmp_path, file_ext)
    finally:
        os.unlink(tmp_path)

# ================= 3. 网页界面区 =================
st.set_page_config(page_title="营销速记助手", page_icon="📢")
st.title("📢 加能站营销速记助手")

tab1, tab2 = st.tabs(["📄 速记生成", "🔍 往期查找"])

# --- 功能一：速记生成 ---
with tab1:
    st.subheader("上传活动文件，生成速记卡和口诀")
    uploaded_file = st.file_uploader("支持 PDF / Word / PPT / TXT 格式", type=["pdf", "docx", "pptx", "txt"])

    if uploaded_file is not None:
        if st.button("✨ 生成速记和口诀"):
            with st.spinner("AI 正在努力读取文件并生成..."):
                extracted_text = parse_uploaded(uploaded_file)

                if not extracted_text.strip() or extracted_text.startswith("文件解析失败"):
                    st.error(f"未能从文件中提取到文字。{extracted_text if extracted_text.startswith('文件解析失败') else '请检查文件是否损坏。'}")
                else:
                    # 调用 DeepSeek
                    try:
                        response = client.chat.completions.create(
                            model="deepseek-chat",
                            messages=[
                                {"role": "system", "content": PROMPT},
                                {"role": "user", "content": f"以下是活动资料：\n\n{extracted_text}"}
                            ],
                            temperature=0.3
                        )
                        result = response.choices[0].message.content

                        # 展示结果
                        st.success("生成成功！")
                        st.markdown(result)

                        # 自动存入往期记录
                        with open(DB_FILE, "a", encoding="utf-8") as f:
                            f.write(f"\n\n=== 活动文件：{uploaded_file.name} ===\n")
                            f.write(result)
                        st.info("✅ 已自动保存到本地往期记录中")

                    except Exception as e:
                        st.error(f"AI 调用失败，请检查 API Key 是否正确。错误信息：{e}")

# --- 功能二：往期查找 ---
with tab2:
    st.subheader("查找往期活动内容")

    # 新增：可直接选取本地文件，不再只依赖自动保存的记录
    past_files = st.file_uploader(
        "选择要检索的往期文件（可多选，支持 PDF / Word / PPT / TXT）",
        type=["pdf", "docx", "pptx", "txt"],
        accept_multiple_files=True,
        key="past_files",
    )

    use_local_db = st.checkbox("同时检索自动保存的往期记录", value=True)

    query = st.text_input("输入关键词（如：上个月满减、便利店活动）")

    if st.button("🔍 开始查找"):
        chunks = []

        # 来源一：速记生成时自动累积的记录
        if use_local_db:
            if os.path.exists(DB_FILE):
                with open(DB_FILE, "r", encoding="utf-8") as f:
                    db_text = f.read().strip()
                if db_text:
                    chunks.append(f"【自动保存的往期记录】\n{db_text}")

        # 来源二：本次手动选取的本地文件
        for pf in past_files or []:
            text = parse_uploaded(pf)
            if text.strip() and not text.startswith("文件解析失败"):
                chunks.append(f"【本地文件：{pf.name}】\n{text}")
            elif text.startswith("文件解析失败"):
                st.warning(f"{pf.name} 解析失败：{text}")

        if not chunks:
            st.warning("没有可检索的内容。请先选取本地文件，或到“速记生成”页面生成一次。")
        elif not query.strip():
            st.warning("请先输入关键词。")
        else:
            history_data = "\n\n".join(chunks)
            st.caption(f"检索范围：{len(chunks)} 个来源，共 {len(history_data)} 字")

            with st.spinner("正在翻阅往期记录..."):
                # 让 AI 帮忙检索（要求精准聚焦，不准全盘托出）
                try:
                    response = client.chat.completions.create(
                        model="deepseek-chat",
                        messages=[
                            {"role": "system", "content": "你是一个精准的数据检索助手。请根据用户提供的【历史记录库】，回答用户的【查询词】。如果找到相关活动，请只提取与该查询词（特定品类或活动）强相关的规则内容。严禁把包含该品类的整期活动全部输出。比如用户查“便利店”，就只输出便利店相关的规则，不要输出汽油活动。如果找不到，请直接回答“未找到相关活动”。不要自己编造。"},
                            {"role": "user", "content": f"【历史记录库】：\n{history_data}\n\n【查询词】：{query}"}
                        ],
                        temperature=0.1
                    )
                    st.markdown("### 查找结果：")
                    st.markdown(response.choices[0].message.content)
                except Exception as e:
                    st.error(f"查找失败：{e}")
