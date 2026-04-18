import time
import os.path
import os
import json
import re
from flask import Flask, request, jsonify, render_template_string
from werkzeug.utils import secure_filename
import docx
import pdfplumber
from openai import OpenAI

# 尝试导入 win32com（用于 .doc 解析），若失败则仅提示
try:
    import win32com.client as win32

    WORD_AVAILABLE = True
except ImportError:
    WORD_AVAILABLE = False
    print("警告：未安装 pywin32，将无法解析 .doc 文件。")

# ========== 加载配置 ==========
try:
    import config

    API_KEY = config.api_key
    BASE_URL = config.base_url
except ImportError:
    print("错误：请创建 config.py 文件并填写 API Key！")
    exit(1)

# ========== Flask 初始化 ==========
app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB
app.config['JSON_AS_ASCII'] = False

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# ========== 智谱 AI 客户端 ==========
client = OpenAI(api_key=API_KEY, base_url=BASE_URL)

# ========== 关键词权重（AI 失败时降级使用） ==========
KEYWORDS = {
    "Python": 10, "Flask": 8, "Django": 8,
    "MySQL": 5, "PostgreSQL": 5, "SQL": 5,
    "Linux": 5, "Git": 5, "Docker": 8,
    "人工智能": 5, "机器学习": 6, "数据分析": 5,
    "Java": 7, "Spring": 7, "JavaScript": 5,
    "简历": 0, "姓名": 0, "电话": 0
}


# ========== 文件解析函数 ==========
def extract_text_from_pdf(filepath):
    """使用 pdfplumber 提取 PDF 文本（含表格）"""
    text = ""
    with pdfplumber.open(filepath) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
            for table in page.extract_tables():
                for row in table:
                    row_text = " ".join([cell if cell else "" for cell in row])
                    text += row_text + "\n"
    return text


def extract_text_from_docx(filepath):
    """提取 .docx 文本"""
    doc = docx.Document(filepath)
    return "\n".join([para.text for para in doc.paragraphs])


def extract_text_from_doc(filepath):
    """提取 .doc 文本（需安装 Word）"""
    if not WORD_AVAILABLE:
        raise Exception("未安装 pywin32 或 Word，无法解析 .doc 文件")
    word = win32.Dispatch("Word.Application")
    word.Visible = False
    try:
        doc = word.Documents.Open(filepath)
        text = doc.Content.Text
        doc.Close()
        return text
    finally:
        word.Quit()


# ========== 岗位要求库 ==========
JOB_REQUIREMENTS = {
    "Python开发": """
【岗位硬性要求】
1. 必须熟练掌握 Python 编程语言。
2. 至少熟悉一种 Web 框架（Flask/Django/FastAPI）。
3. 了解数据库基本操作（MySQL/PostgreSQL）。
4. 加分项：Linux、Git、Docker、机器学习基础。
""",
    "Java开发": """
【岗位硬性要求】
1. 必须熟练掌握 Java 编程语言。
2. 至少熟悉一种 Java Web 框架（Spring Boot/Spring MVC）。
3. 了解数据库基本操作（MySQL/Oracle）。
4. 加分项：微服务、JVM 调优、多线程。
""",
    "数据分析": """
【岗位硬性要求】
1. 必须熟练使用 Python 或 R 语言。
2. 掌握 SQL 进行数据查询。
3. 熟悉常用数据分析库（Pandas/NumPy）。
4. 加分项：数据可视化（Tableau/Power BI）、机器学习基础。
"""
}


def ai_evaluate_resume(text, job_type="Python开发"):
    """
    调用大模型严格评估简历，根据岗位类型动态调整要求。
    """
    # 获取对应岗位要求，若未匹配则使用默认 Python 开发
    requirements = JOB_REQUIREMENTS.get(job_type, JOB_REQUIREMENTS["Python开发"])

    prompt = f"""你是一位严格的资深技术面试官。请根据以下【岗位要求】评估候选人的简历内容，给出客观分数。

{requirements}

【评分标准】
- 90-100分：完全满足硬性要求，且有多个加分项。
- 70-89分：满足硬性要求，有一两个加分项。
- 50-69分：基本满足硬性要求，但技术深度不足。
- 30-49分：只掌握部分技能，明显不符合岗位。
- 0-29分：完全不相关（例如只写了Office、沟通能力等）。

【输出格式】
只返回一个纯 JSON 对象，不要包含任何其他文字、注释或 Markdown 标记。格式如下：
{{"score": 0-100的整数, "tech_stack": ["技术1", "技术2", ...], "suggestion": "简短评价，20字以内"}}

【简历内容】
{text[:3000]}
"""
    try:
        response = client.chat.completions.create(
            model="glm-4-flash",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.1
        )
        result = response.choices[0].message.content
        json_str = re.sub(r'```json|```', '', result).strip()
        data = json.loads(json_str)
        return data
    except Exception as e:
        print(f"AI 评估失败，降级为关键词打分: {e}")
        return None


def calculate_score(text):
    """关键词匹配打分（降级方案）"""
    score = 0
    matched = []
    text_lower = text.lower()
    for kw, weight in KEYWORDS.items():
        if weight == 0:
            continue
        if kw.isascii():
            count = text_lower.count(kw.lower())
        else:
            count = text.count(kw)
        if count > 0:
            score += weight * count
            matched.append(f"{kw}(x{count})")
    score = max(score, 20)
    score = min(score, 100)
    return score, matched


def generate_suggestion(score, matched):
    if score >= 80:
        sug = "技术栈非常匹配，强烈推荐面试。"
    elif score >= 60:
        sug = "基础技能符合要求，建议安排初试。"
    else:
        sug = "技能匹配度一般，可放入备选池。"
    if matched:
        sug += f" 匹配关键词：{', '.join(matched[:5])}"
    return sug


# ========== 前端 HTML 页面（新增岗位选择下拉框） ==========
HTML_PAGE = '''
<!DOCTYPE html>
<html lang="zh">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>AI简历智能筛选</title>
    <style>
        * { margin: 0; padding: 0; box-sizing: border-box; font-family: system-ui, 'Segoe UI', Roboto, sans-serif; }
        body {
            min-height: 100vh;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            display: flex;
            justify-content: center;
            align-items: center;
            padding: 24px;
        }
        .card {
            background: rgba(255,255,255,0.95);
            backdrop-filter: blur(10px);
            border-radius: 32px;
            box-shadow: 0 20px 40px rgba(0,0,0,0.15);
            width: 100%;
            max-width: 1200px;
            padding: 32px;
        }
        h1 {
            font-size: 2.2rem;
            font-weight: 600;
            background: linear-gradient(135deg, #667eea, #764ba2);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            background-clip: text;
            margin-bottom: 8px;
        }
        .subtitle {
            color: #5a6874;
            margin-bottom: 32px;
            font-size: 1rem;
            border-left: 4px solid #667eea;
            padding-left: 16px;
        }
        .job-selector {
            margin-bottom: 24px;
            display: flex;
            align-items: center;
            gap: 12px;
        }
        .job-selector label {
            font-weight: 500;
            color: #1e293b;
        }
        .job-selector select {
            padding: 10px 20px;
            border-radius: 40px;
            border: 1px solid #ccd7e4;
            background: white;
            font-size: 1rem;
            cursor: pointer;
            outline: none;
        }
        .upload-area {
            border: 2px dashed #ccd7e4;
            border-radius: 24px;
            padding: 40px 20px;
            text-align: center;
            background: #fafbfc;
            margin-bottom: 32px;
        }
        .upload-area:hover { border-color: #667eea; background: #f0f3ff; }
        .upload-area input { display: none; }
        .upload-label {
            display: inline-block;
            background: linear-gradient(135deg, #667eea, #764ba2);
            color: white;
            padding: 12px 28px;
            border-radius: 60px;
            font-weight: 500;
            cursor: pointer;
            box-shadow: 0 6px 14px rgba(102,126,234,0.3);
        }
        .file-hint { margin-top: 16px; color: #6c7a89; font-size: 0.9rem; }
        .file-list {
            margin: 20px 0;
            max-height: 120px;
            overflow-y: auto;
            text-align: left;
            background: #fff;
            border-radius: 16px;
            padding: 8px 16px;
        }
        .file-item { padding: 6px 0; border-bottom: 1px solid #eee; }
        .analyze-btn {
            background: #1e293b;
            color: white;
            border: none;
            padding: 14px 32px;
            font-size: 1.1rem;
            border-radius: 60px;
            font-weight: 600;
            cursor: pointer;
            width: 100%;
            margin-bottom: 20px;
        }
        .result-table {
            width: 100%;
            border-collapse: collapse;
            margin-top: 24px;
            border-radius: 20px;
            overflow: hidden;
        }
        .result-table th { background: #f1f5f9; padding: 16px 12px; text-align: left; }
        .result-table td { padding: 14px 12px; border-bottom: 1px solid #e2e8f0; background: white; }
        .badge { background: #e6f7e6; color: #2e7d32; padding: 4px 10px; border-radius: 30px; }
        .control-bar { display: flex; justify-content: space-between; margin-top: 20px; }
    </style>
</head>
<body>
<div class="card">
    <h1>📄 AI简历智能筛选</h1>
    <div class="subtitle">批量上传 · 岗位匹配 · AI语义理解 · 即时建议</div>

    <!-- 新增：岗位选择下拉框 -->
    <div class="job-selector">
        <label>🎯 选择目标岗位：</label>
        <select id="jobSelect">
            <option value="Python开发" selected>Python 开发工程师</option>
            <option value="Java开发">Java 开发工程师</option>
            <option value="数据分析">数据分析师</option>
        </select>
    </div>

    <div class="upload-area" id="dropZone">
        <input type="file" id="fileInput" accept=".pdf,.docx,.doc" multiple>
        <label for="fileInput" class="upload-label">➕ 选择简历文件 (支持多选/拖拽)</label>
        <div class="file-hint">支持 PDF / Word (.doc/.docx) · 最大 50MB</div>
        <div id="fileListDisplay" class="file-list"></div>
    </div>

    <button id="analyzeBtn" class="analyze-btn">✨ 开始智能分析</button>

    <div class="control-bar">
        <div>
            <label>排序：</label>
            <select id="sortSelect" style="padding:6px 12px;border-radius:20px;">
                <option value="default">默认顺序</option>
                <option value="score-desc">分数 ↓</option>
                <option value="score-asc">分数 ↑</option>
            </select>
        </div>
        <div>
            <label>最低分：</label>
            <input type="number" id="filterScore" min="0" max="100" placeholder="60" style="width:70px;padding:6px;border-radius:20px;">
            <button id="applyFilterBtn" style="margin-left:8px;padding:6px 16px;border-radius:20px;background:#667eea;color:white;border:none;">筛选</button>
        </div>
    </div>

    <div id="resultsContainer"></div>
</div>

<script>
    const fileInput = document.getElementById('fileInput');
    const dropZone = document.getElementById('dropZone');
    const fileListDisplay = document.getElementById('fileListDisplay');
    const analyzeBtn = document.getElementById('analyzeBtn');
    const resultsDiv = document.getElementById('resultsContainer');
    const jobSelect = document.getElementById('jobSelect');
    let selectedFiles = [];
    let rawResults = [];

    function updateFileList() {
        fileListDisplay.innerHTML = '';
        if (selectedFiles.length === 0) {
            fileListDisplay.innerHTML = '<div style="color:#999; text-align:center; padding:12px;">暂无文件</div>';
            return;
        }
        selectedFiles.forEach(f => {
            const div = document.createElement('div');
            div.className = 'file-item';
            div.innerHTML = `📄 ${f.name} (${(f.size/1024).toFixed(1)} KB)`;
            fileListDisplay.appendChild(div);
        });
    }

    fileInput.addEventListener('change', e => {
        selectedFiles = Array.from(e.target.files);
        updateFileList();
    });

    dropZone.addEventListener('dragover', e => e.preventDefault());
    dropZone.addEventListener('drop', e => {
        e.preventDefault();
        const files = Array.from(e.dataTransfer.files).filter(f => f.name.match(/\.(pdf|docx?)$/i));
        if (files.length) { selectedFiles = files; updateFileList(); }
        else alert('仅支持 PDF/DOC/DOCX');
    });

    analyzeBtn.addEventListener('click', async () => {
        if (!selectedFiles.length) return alert('请选择文件');
        analyzeBtn.disabled = true;
        analyzeBtn.textContent = 'AI 分析中...';
        resultsDiv.innerHTML = '<div style="padding:20px;text-align:center;">⏳ 正在解析并调用大模型评估...</div>';

        const formData = new FormData();
        selectedFiles.forEach(f => formData.append('resumes', f));
        // 将岗位类型附加到请求中
        formData.append('job_type', jobSelect.value);

        try {
            const res = await fetch('/batch_upload', { method: 'POST', body: formData });
            const data = await res.json();
            rawResults = data;
            renderResults(rawResults);
        } catch (e) {
            resultsDiv.innerHTML = `<div style="color:red;">请求失败: ${e.message}</div>`;
        } finally {
            analyzeBtn.disabled = false;
            analyzeBtn.textContent = '✨ 开始智能分析';
        }
    });

    function renderResults(results) {
    if (!results || results.length === 0) {
        resultsDiv.innerHTML = '<div style="padding:20px;color:#999;">暂无有效结果，请检查简历格式或查看控制台。</div>';
        return;
    }
    let html = '<table class="result-table"><thead><tr><th>简历文件</th><th>匹配分</th><th>核心技术栈</th><th>面试建议</th></tr></thead><tbody>';
    results.forEach(r => {
        if (r.error) {
            html += `<tr><td><strong>${r.filename}</strong></td><td colspan="3" style="color:#c0392b; background:#fdedec;">错误：${r.error}</td></tr>`;
        } else {
            const tech = (r.matched_keywords || []).join(' · ');
            const score = r.score !== undefined ? r.score : '?';
            html += `<tr><td><strong>${r.filename}</strong></td><td><span class="badge">${score} 分</span></td><td>${tech || '未识别'}</td><td>${r.suggestion || '无'}</td></tr>`;
        }
    });
    html += '</tbody></table>';
    resultsDiv.innerHTML = html;
}

    document.getElementById('applyFilterBtn').addEventListener('click', () => {
        const min = parseInt(document.getElementById('filterScore').value) || 0;
        renderResults(rawResults.filter(r => r.score >= min));
    });
</script>
</body>
</html>
'''


# ========== 路由 ==========
@app.route('/')
def index():
    return render_template_string(HTML_PAGE)


@app.route('/batch_upload', methods=['POST'])
@app.route('/batch_upload', methods=['POST'])
def batch_upload():
    files = request.files.getlist('resumes')
    job_type = request.form.get('job_type', 'Python开发')
    if not files:
        return jsonify({"error": "无文件"}), 400

    results = []
    for file in files:
        if file.filename == '':
            continue

        original_filename = file.filename
        safe_filename = secure_filename(original_filename)
        # 如果 secure_filename 返回空字符串，则使用时间戳命名
        if not safe_filename:
            safe_filename = f"resume_{int(time.time())}.tmp"

        print(f"\n===== 处理文件: {original_filename} =====")
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], safe_filename)
        file.save(filepath)

        # 用原始文件名判断扩展名
        ext = os.path.splitext(original_filename)[1].lower()
        if ext not in ['.pdf', '.docx', '.doc']:
            print(f"不支持的文件扩展名: {ext}")
            os.remove(filepath)
            results.append({
                "filename": original_filename,
                "error": f"不支持的文件格式（仅支持 .pdf/.docx/.doc）"
            })
            continue

        # 解析文本
        text = ""
        try:
            if ext == '.pdf':
                print("识别为 PDF，开始解析...")
                text = extract_text_from_pdf(filepath)
            elif ext == '.docx':
                print("识别为 DOCX，开始解析...")
                text = extract_text_from_docx(filepath)
            elif ext == '.doc':
                print("识别为 DOC，开始解析...")
                text = extract_text_from_doc(filepath)
        except Exception as e:
            print(f"文件解析失败: {e}")
            os.remove(filepath)
            results.append({
                "filename": original_filename,
                "error": f"解析失败: {str(e)}"
            })
            continue

        os.remove(filepath)

        print(f"提取文本长度: {len(text)}")
        if len(text.strip()) == 0:
            print("警告：提取的文本为空！可能是扫描件或加密 PDF。")
            results.append({
                "filename": original_filename,
                "score": 0,
                "matched_keywords": [],
                "suggestion": "❌ 无法提取文字，请上传文字版 PDF 或 Word。",
                "error": "empty_text"
            })
            continue

        # AI 评估
        print("正在调用 AI 评估...")
        ai_result = ai_evaluate_resume(text, job_type)
        if ai_result:
            score = ai_result.get("score", 50)
            tech_stack = ai_result.get("tech_stack", [])
            suggestion = ai_result.get("suggestion", "建议人工评估")
            matched_keywords = [f"{t}(AI)" for t in tech_stack]
            print(f"AI 打分成功: {score} 分")
        else:
            print("AI 评估失败，降级为关键词打分。")
            score, matched_keywords = calculate_score(text)
            suggestion = generate_suggestion(score, matched_keywords)

        results.append({
            "filename": original_filename,
            "score": score,
            "matched_keywords": matched_keywords,
            "suggestion": suggestion
        })

    print(f"\n最终返回结果数量: {len(results)}")
    return jsonify(results)


if __name__ == '__main__':
    app.run(debug=True, port=5000)