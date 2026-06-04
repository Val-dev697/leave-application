from flask import Flask, request, send_file, render_template_string
from docxtpl import DocxTemplate
from io import BytesIO
import re

app = Flask(__name__)

TEMPLATE_PATH = "Model 请假申请.docx"

# 同学需要填写的信息
# 已删除：leave_type 请假类型
# 已删除：course_or_event 请假课程或事项
FIELDS = [
    ("name", "姓名"),
    ("student_id", "学号"),
    ("college", "学院"),
    ("class_name", "专业班级"),
    ("phone", "联系电话"),
    ("start_time", "请假开始时间"),
    ("end_time", "请假结束时间"),
    ("reason", "请假原因"),
    ("teacher", "辅导员或任课老师姓名"),
    ("apply_date", "申请日期"),
]

HTML_FORM = """
<!doctype html>
<html lang="zh-CN">
<head>
    <meta charset="utf-8">
    <title>金融学院请假申请智能生成器</title>
    <meta name="viewport" content="width=device-width, initial-scale=1">

    <style>
        * {
            box-sizing: border-box;
        }

        body {
            margin: 0;
            min-height: 100vh;
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", Arial, sans-serif;
            color: #e5e7eb;
            background:
                radial-gradient(circle at top left, rgba(56, 189, 248, 0.22), transparent 32%),
                radial-gradient(circle at bottom right, rgba(59, 130, 246, 0.18), transparent 35%),
                linear-gradient(135deg, #020617 0%, #0f172a 45%, #111827 100%);
        }

        .page {
            width: 100%;
            min-height: 100vh;
            padding: 48px 18px;
            display: flex;
            align-items: center;
            justify-content: center;
        }

        .shell {
            width: 100%;
            max-width: 980px;
            display: grid;
            grid-template-columns: 0.9fr 1.3fr;
            gap: 28px;
            align-items: stretch;
        }

        .intro {
            position: relative;
            overflow: hidden;
            border: 1px solid rgba(148, 163, 184, 0.24);
            border-radius: 28px;
            padding: 34px;
            background:
                linear-gradient(145deg, rgba(15, 23, 42, 0.88), rgba(15, 23, 42, 0.55));
            box-shadow: 0 24px 80px rgba(0, 0, 0, 0.35);
        }

        .intro::before {
            content: "";
            position: absolute;
            width: 180px;
            height: 180px;
            right: -70px;
            top: -70px;
            border-radius: 50%;
            background: rgba(56, 189, 248, 0.16);
            filter: blur(4px);
        }

        .badge {
            display: inline-flex;
            align-items: center;
            gap: 8px;
            padding: 8px 12px;
            border: 1px solid rgba(125, 211, 252, 0.35);
            border-radius: 999px;
            color: #7dd3fc;
            background: rgba(14, 165, 233, 0.09);
            font-size: 13px;
            letter-spacing: 0.3px;
        }

        .dot {
            width: 7px;
            height: 7px;
            border-radius: 999px;
            background: #22c55e;
            box-shadow: 0 0 16px #22c55e;
        }

        h1 {
            margin: 26px 0 16px;
            font-size: 38px;
            line-height: 1.15;
            letter-spacing: -0.5px;
        }

        .subtitle {
            color: #94a3b8;
            font-size: 15px;
            line-height: 1.8;
            margin-bottom: 28px;
        }

        .steps {
            display: grid;
            gap: 14px;
            margin-top: 28px;
        }

        .step {
            display: flex;
            gap: 12px;
            align-items: flex-start;
            color: #cbd5e1;
            font-size: 14px;
        }

        .step-num {
            width: 26px;
            height: 26px;
            flex: 0 0 26px;
            border-radius: 9px;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            background: rgba(56, 189, 248, 0.13);
            color: #7dd3fc;
            border: 1px solid rgba(125, 211, 252, 0.22);
            font-weight: 700;
        }

        .panel {
            border: 1px solid rgba(148, 163, 184, 0.24);
            border-radius: 28px;
            padding: 30px;
            background: rgba(15, 23, 42, 0.78);
            backdrop-filter: blur(18px);
            box-shadow: 0 24px 80px rgba(0, 0, 0, 0.38);
        }

        .panel-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            margin-bottom: 22px;
        }

        .panel-title {
            margin: 0;
            font-size: 22px;
            font-weight: 700;
        }

        .status {
            padding: 6px 10px;
            border-radius: 999px;
            font-size: 12px;
            color: #bae6fd;
            background: rgba(14, 165, 233, 0.12);
            border: 1px solid rgba(125, 211, 252, 0.25);
            white-space: nowrap;
        }

        form {
            display: grid;
            gap: 16px;
        }

        .grid {
            display: grid;
            grid-template-columns: repeat(2, minmax(0, 1fr));
            gap: 16px;
        }

        .field {
            display: grid;
            gap: 7px;
        }

        .field.full {
            grid-column: 1 / -1;
        }

        label {
            color: #cbd5e1;
            font-size: 13px;
            font-weight: 600;
        }

        input,
        textarea {
            width: 100%;
            border: 1px solid rgba(148, 163, 184, 0.26);
            outline: none;
            border-radius: 15px;
            padding: 12px 14px;
            color: #f8fafc;
            background: rgba(2, 6, 23, 0.58);
            transition: 0.2s ease;
            font-size: 14px;
        }

        textarea {
            min-height: 112px;
            resize: vertical;
            line-height: 1.7;
        }

        input::placeholder,
        textarea::placeholder {
            color: #64748b;
        }

        input:focus,
        textarea:focus {
            border-color: rgba(56, 189, 248, 0.85);
            box-shadow: 0 0 0 4px rgba(56, 189, 248, 0.12);
            background: rgba(2, 6, 23, 0.78);
        }

        .actions {
            margin-top: 10px;
            display: flex;
            gap: 14px;
            align-items: center;
        }

        button {
            width: 100%;
            border: 0;
            border-radius: 16px;
            padding: 14px 18px;
            cursor: pointer;
            color: #031420;
            font-weight: 800;
            font-size: 15px;
            letter-spacing: 0.5px;
            background: linear-gradient(135deg, #67e8f9 0%, #38bdf8 45%, #60a5fa 100%);
            box-shadow: 0 14px 38px rgba(56, 189, 248, 0.26);
            transition: 0.2s ease;
        }

        button:hover {
            transform: translateY(-1px);
            box-shadow: 0 18px 46px rgba(56, 189, 248, 0.34);
        }

        button:active {
            transform: translateY(0);
        }

        .note {
            margin-top: 16px;
            color: #94a3b8;
            font-size: 12px;
            line-height: 1.7;
        }

        .footer {
            margin-top: 20px;
            padding-top: 18px;
            border-top: 1px solid rgba(148, 163, 184, 0.16);
            color: #64748b;
            font-size: 12px;
        }

        @media (max-width: 860px) {
            .shell {
                grid-template-columns: 1fr;
            }

            h1 {
                font-size: 32px;
            }
        }

        @media (max-width: 560px) {
            .page {
                padding: 24px 12px;
            }

            .intro,
            .panel {
                border-radius: 22px;
                padding: 22px;
            }

            .grid {
                grid-template-columns: 1fr;
            }

            .panel-header {
                align-items: flex-start;
                flex-direction: column;
            }
        }
    </style>
</head>

<body>
    <main class="page">
        <section class="shell">
            <aside class="intro">
                <div class="badge">
                    <span class="dot"></span>
                    Financial College Workflow
                </div>

                <h1>请假申请<br>智能生成器</h1>

                <p class="subtitle">
                    填写基础信息后，系统将自动套用学院请假申请模板，
                    生成可直接下载、打印的 Word 文档。
                </p>

                <div class="steps">
                    <div class="step">
                        <span class="step-num">1</span>
                        <span>填写姓名、学号、班级、联系方式等基础信息。</span>
                    </div>
                    <div class="step">
                        <span class="step-num">2</span>
                        <span>系统自动写入《请假申请》模板，保持原有 Word 格式。</span>
                    </div>
                    <div class="step">
                        <span class="step-num">3</span>
                        <span>生成文件名：请假申请_姓名_学号.docx。</span>
                    </div>
                </div>

                <div class="footer">
                    Design for work · Calm · Clear · Printable
                </div>
            </aside>

            <section class="panel">
                <div class="panel-header">
                    <h2 class="panel-title">填写申请信息</h2>
                    <div class="status">DOCX 自动生成</div>
                </div>

                <form method="post" action="/generate">
                    <div class="grid">
                        <div class="field">
                            <label>姓名</label>
                            <input name="name" placeholder="例如：张三" required>
                        </div>

                        <div class="field">
                            <label>学号</label>
                            <input name="student_id" placeholder="例如：20230001" required>
                        </div>

                        <div class="field">
                            <label>学院</label>
                            <input name="college" value="金融学院" required>
                        </div>

                        <div class="field">
                            <label>专业班级</label>
                            <input name="class_name" placeholder="例如：金融2301班" required>
                        </div>

                        <div class="field">
                            <label>联系电话</label>
                            <input name="phone" placeholder="例如：13800000000" required>
                        </div>

                        <div class="field">
                            <label>辅导员或任课老师姓名</label>
                            <input name="teacher" placeholder="例如：李老师" required>
                        </div>

                        <div class="field">
                            <label>请假开始时间</label>
                            <input name="start_time" placeholder="例如：2026年6月10日 8:00" required>
                        </div>

                        <div class="field">
                            <label>请假结束时间</label>
                            <input name="end_time" placeholder="例如：2026年6月10日 18:00" required>
                        </div>

                        <div class="field full">
                            <label>请假原因</label>
                            <textarea name="reason" placeholder="请简要说明请假原因，例如：因身体不适需前往医院就诊。" required></textarea>
                        </div>

                        <div class="field full">
                            <label>申请日期</label>
                            <input name="apply_date" placeholder="例如：2026年6月4日" required>
                        </div>
                    </div>

                    <div class="actions">
                        <button type="submit">生成请假申请 Word</button>
                    </div>

                    <p class="note">
                        提交后将自动下载 Word 文件。文件名称会自动生成为：
                        请假申请_姓名_学号.docx
                    </p>
                </form>
            </section>
        </section>
    </main>
</body>
</html>
"""


def clean_filename_part(text):
    """
    清理文件名中的特殊字符，避免下载文件名出错。
    """
    text = str(text).strip()
    text = re.sub(r'[\\/:*?"<>|]', "", text)
    return text


def get_data_from_request():
    """
    同时支持网页表单提交和智能体/API JSON 提交。
    """
    if request.is_json:
        data = request.get_json()
    else:
        data = request.form.to_dict()

    cleaned = {}

    for key, label in FIELDS:
        cleaned[key] = str(data.get(key, "")).strip()

    # 为了兼容旧模板：
    # 如果你的 Model 请假申请.docx 里还残留 {{ leave_type }} 或 {{ course_or_event }}，
    # 这里会自动填成空白，避免生成失败。
    cleaned["leave_type"] = ""
    cleaned["course_or_event"] = ""

    return cleaned


def validate_data(data):
    """
    检查必填项。
    """
    missing = []

    for key, label in FIELDS:
        if not data.get(key):
            missing.append(label)

    return missing


@app.route("/", methods=["GET"])
def index():
    return render_template_string(HTML_FORM)


@app.route("/generate", methods=["POST"])
def generate_docx():
    data = get_data_from_request()
    missing = validate_data(data)

    if missing:
        return {
            "error": "缺少必填信息",
            "missing_fields": missing
        }, 400

    doc = DocxTemplate(TEMPLATE_PATH)
    doc.render(data)

    file_stream = BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)

    name = clean_filename_part(data["name"])
    student_id = clean_filename_part(data["student_id"])
    filename = f"请假申请_{name}_{student_id}.docx"

    return send_file(
        file_stream,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )


if __name__ == "__main__":
    app.run(debug=True)
