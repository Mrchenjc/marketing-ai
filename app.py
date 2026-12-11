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

# 核心提示词（已修改：取消200字限制，要求分类）
PROMPT = """# 角色
你是加能站营销速记助手。读者是一线加油员和店员。
顾客会问"这个多少钱、有什么活动、好在哪"，他们要能立刻答上来。

# 只输出三样
1. 价格：现价、优惠多少、什么门槛（换购价、积分、满额）
2. 活动：哪天、什么条件、能不能叠加
3. 卖点：一句话，8字以内，顾客听得懂的好处

# 一律不写
- 操作步骤、员工动作、陈列、报货、系统取数、考核排名、加分规则
- 话术原文、开场白、称呼语、寒暄（只从话术里抽卖点关键词）
- 背景、意义、对接人、你的建议或总结

# 格式
【价格活动表】
| 产品 | 现价/优惠 | 活动与门槛 | 卖点 |
一行一个产品，卖点超8字就砍，最多20行

【口诀】1句，20字以内，只含价格和产品名。

【待确认】最多3条，只列"说不清就会报错价"的；没有写"无"。

# 硬要求
- 全篇200字以内
- 只用资料里的数字，不推测；资料没写价格就写"未标价"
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
                # 保存临时文件
                file_ext = uploaded_file.name.split(".")[-1].lower()
                with tempfile.NamedTemporaryFile(delete=False, suffix=f".{file_ext}") as tmp:
                    tmp.write(uploaded_file.getvalue())
                    tmp_path = tmp.name

                # 本地提取文字
                extracted_text = extract_text(tmp_path, file_ext)
                os.unlink(tmp_path) # 删掉临时文件

                if not extracted_text.strip():
                    st.error("未能从文件中提取到文字，请检查文件是否损坏。")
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
    query = st.text_input("输入关键词（如：上个月满减、便利店活动）")
    
    if st.button("🔍 开始查找"):
        if not os.path.exists(DB_FILE):
            st.warning("本地还没有往期记录哦，请先去“速记生成”页面上传文件。")
        else:
            with st.spinner("正在翻阅往期记录..."):
                with open(DB_FILE, "r", encoding="utf-8") as f:
                    history_data = f.read()
                
                # 让 AI 帮忙检索（已修改：要求精准聚焦，不准全盘托出）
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
