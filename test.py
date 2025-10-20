from flask import Flask, request, jsonify
import os
import re
import json
import tempfile
import requests
from docx import Document
import PyPDF2
from flask_cors import CORS
import logging
import uuid

# 配置日志
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

app = Flask(__name__)

# 修复CORS配置
CORS(app, resources={
    r"/api/*": {
        "origins": ["http://172.16.99.54:20600", "http://localhost:*"],
        "methods": ["GET", "POST", "OPTIONS"],
        "allow_headers": ["Content-Type", "Authorization"]
    }
})

# 文件存储目录
# BASE_DIR = "C:/Users/Administrator/Desktop/123"
BASE_DIR = "/app/data"  # 容器内的统一路径
os.makedirs(BASE_DIR, exist_ok=True)


def read_docx(file_path):
    """读取docx文件内容"""
    try:
        doc = Document(file_path)
        full_text = [para.text for para in doc.paragraphs]
        return '\n'.join(full_text)
    except Exception as e:
        logger.error(f"读取docx文件失败: {file_path}, 错误: {str(e)}")
        raise Exception(f"读取docx文件失败: {str(e)}")


def read_pdf(file_path):
    """读取PDF文件内容"""
    try:
        with open(file_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            full_text = [page.extract_text() or "" for page in pdf_reader.pages]
            return '\n'.join(full_text)
    except Exception as e:
        logger.error(f"读取PDF文件失败: {file_path}, 错误: {str(e)}")
        raise Exception(f"读取PDF文件失败: {str(e)}")


def read_file_by_extension(file_path):
    """根据扩展名读取文件"""
    _, extension = os.path.splitext(file_path)
    extension = extension.lower()
    logger.info(f"读取文件: {file_path}, 格式: {extension}")

    if extension == '.docx':
        return read_docx(file_path)
    elif extension == '.pdf':
        return read_pdf(file_path)
    else:
        logger.error(f"不支持的文件格式: {extension}")
        raise Exception(f"不支持的文件格式: {extension}（仅支持docx/pdf）")


def preprocess_text(parsed_text):
    """预处理文本，统一格式"""
    text = parsed_text.replace("　", " ").strip()
    text = re.sub(r"\n{3,}", "\n\n", text)
    text = re.sub(r" +", " ", text)
    return text


def is_content_equal_ignore_fills(standard_content, upload_content):
    """忽略填写项比较内容是否一致"""
    fill_pattern = re.compile(r"\{\{fill\}\}", re.IGNORECASE)
    standard_clean = fill_pattern.sub("", standard_content)
    upload_clean = fill_pattern.sub("", upload_content)

    standard_clean = re.sub(r'\s+', ' ', standard_clean.strip())
    upload_clean = re.sub(r'\s+', ' ', upload_clean.strip())
    return standard_clean == upload_clean


def find_all_differences_separate(standard_content, upload_content):
    """查找并返回详细差异"""
    differences = []
    standard_lines = standard_content.split('\n')
    upload_lines = upload_content.split('\n')
    max_lines = max(len(standard_lines), len(upload_lines))

    for i in range(max_lines):
        if i >= len(standard_lines):
            differences.append(f"第{i + 1}行：新合同多出内容 - '{upload_lines[i][:100]}...'")
            continue
        if i >= len(upload_lines):
            differences.append(f"第{i + 1}行：标准合同有内容但新合同缺失 - '{standard_lines[i][:100]}...'")
            continue

        std_line = standard_lines[i]
        upl_line = upload_lines[i]
        if std_line == upl_line:
            continue

        line_pattern = re.escape(std_line).replace(r"\{\{fill\}\}", r"[^\n]*?")
        try:
            if re.compile(f"^{line_pattern}$").fullmatch(upl_line):
                continue
        except re.error:
            pass

        std_chars = list(std_line)
        upl_chars = list(upl_line)
        min_len = min(len(std_chars), len(upl_chars))
        j = 0
        while j < min_len:
            if "{{fill}}" in std_line[max(0, j - 7):j + 7]:
                fill_start = std_line.find("{{fill}}", max(0, j - 7))
                j = fill_start + 7 if fill_start != -1 else j + 1
                continue

            if std_chars[j] != upl_chars[j]:
                context_start = max(0, j - 30)
                context_end = min(max(len(std_line), len(upl_line)), j + 30)
                std_context = std_line[context_start:context_end].replace("{{fill}}", "[填写项]")
                upl_context = upl_line[context_start:context_end]
                differences.append(
                    f"第{i + 1}行，第{j + 1}个字符差异：\n标准: '{std_context}'\n新合同: '{upl_context}'"
                )
                break
            j += 1

        if len(std_line) != len(upl_line) and not any(f"第{i + 1}行" in d for d in differences):
            std_context = std_line[:100].replace("{{fill}}", "[填写项]") + ("..." if len(std_line) > 100 else "")
            upl_context = upl_line[:100] + ("..." if len(upl_line) > 100 else "")
            differences.append(f"第{i + 1}行长度不同：\n标准: '{std_context}'\n新合同: '{upl_context}'")

    return differences


def compare_contracts(upload_text, standard_text):
    """对比合同内容"""
    processed_upload = preprocess_text(upload_text)
    processed_standard = preprocess_text(standard_text)
    errors = {}

    try:
        template_pattern = create_template_pattern(processed_standard)
        if not template_pattern.fullmatch(processed_upload):
            error_details = find_all_differences_separate(processed_standard, processed_upload)
            for i, detail in enumerate(error_details):
                errors[f"错误{i + 1}"] = {"错误类型": "固定内容修改", "具体差异": detail}
    except re.error as e:
        logger.warning(f"正则匹配失败，使用备选对比方式: {str(e)}")
        if not is_content_equal_ignore_fills(processed_standard, processed_upload):
            error_details = find_all_differences_separate(processed_standard, processed_upload)
            for i, detail in enumerate(error_details):
                errors[f"错误{i + 1}"] = {"错误类型": "固定内容修改", "具体差异": detail}

    return errors


def create_template_pattern(standard_content):
    """创建标准合同的正则匹配模式"""
    fill_pattern = re.compile(r"\{\{fill\}\}", re.IGNORECASE)
    pattern = re.escape(standard_content)
    pattern = pattern.replace(r"\{\{fill\}\}", r"[^\n]*?")
    return re.compile(f"^{pattern}$", re.DOTALL | re.MULTILINE)


def calculate_text_similarity(text1, text2):
    """计算文本相似度"""
    if not text1 and not text2:
        return 1.0
    if not text1 or not text2:
        return 0.0

    len1, len2 = len(text1), len(text2)
    dp = [[0] * (len2 + 1) for _ in range(len1 + 1)]

    for i in range(len1 + 1):
        dp[i][0] = i
    for j in range(len2 + 1):
        dp[0][j] = j

    for i in range(1, len1 + 1):
        for j in range(1, len2 + 1):
            dp[i][j] = dp[i - 1][j - 1] if text1[i - 1] == text2[j - 1] else min(dp[i - 1][j], dp[i][j - 1],
                                                                                 dp[i - 1][j - 1]) + 1

    max_len = max(len1, len2)
    return 1 - (dp[len1][len2] / max_len) if max_len != 0 else 1.0


@app.route('/api/download_and_compare', methods=['POST', 'OPTIONS'])
def download_and_compare():
    """下载并对比合同API"""
    if request.method == 'OPTIONS':
        return jsonify({"status": "ok"}), 200

    try:
        # 接收前端发送的参数
        data = request.get_json()
        file_url = data.get('file_url')
        line_name = data.get('line_name')

        logger.info(f"接收合同对比请求：file_url={file_url}, line_name={line_name}")

        if not file_url:
            logger.error("缺少参数：file_url")
            return jsonify({"success": False, "errors": ["缺少file_url参数"]}), 400

        # 下载文件
        try:
            # 关键修改1：加入curl风格请求头，解决Docker环境下载身份识别问题
            headers = {
                "User-Agent": "curl/7.68.0",  # 适配多数Linux服务器的curl版本，若不匹配可通过`curl --version`查看后修改
                "Accept": "*/*"  # 接受所有响应类型，避免服务器因Accept不匹配返回错误页面
            }
            # 发起请求时传入headers，同时用raise_for_status()捕获HTTP错误（如403/404）
            response = requests.get(file_url, headers=headers, stream=True, timeout=30)
            response.raise_for_status()

            # 关键修改2：优先通过文件头部特征识别格式（比Content-Type/URL更可靠）
            content_type = response.headers.get('content-type', '')
            ext = '.bin'  # 默认值
            # 先读取文件前4字节（docx/PDF的特征都在头部），后续需补回临时文件
            temp_bytes = b""
            for chunk in response.iter_content(chunk_size=4, decode_unicode=False):
                temp_bytes = chunk
                break
            # 根据头部特征判断格式
            if temp_bytes.startswith(b'PK\x03\x04'):  # docx本质是ZIP，头部特征为PK\x03\x04
                ext = '.docx'
            elif temp_bytes.startswith(b'%PDF'):  # PDF头部特征为%PDF
                ext = '.pdf'
            # 若头部无特征，再用Content-Type和URL补充判断
            elif 'pdf' in content_type:
                ext = '.pdf'
            elif 'word' in content_type or 'docx' in content_type:
                ext = '.docx'
            elif '.pdf' in file_url.lower():
                ext = '.pdf'
            elif '.docx' in file_url.lower():
                ext = '.docx'

            # 创建临时文件：先写入之前读取的4字节，再写入剩余内容（避免文件缺失）
            with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as temp_file:
                temp_file.write(temp_bytes)  # 补回之前读取的4字节
                for chunk in response.iter_content(chunk_size=8192):
                    temp_file.write(chunk)
                temp_path = temp_file.name

            logger.info(f"文件下载成功：{temp_path}，识别格式为{ext}")
        except Exception as e:
            logger.error(f"下载文件失败：{str(e)}")
            return jsonify({"success": False, "errors": [f"下载文件失败：{str(e)}"]}), 500

        # 读取新合同内容
        try:
            new_content = read_file_by_extension(temp_path)
            if not new_content.strip():
                raise Exception("文件内容为空")
        except Exception as e:
            logger.error(f"读取新合同失败：{str(e)}")
            return jsonify({"success": False, "errors": [f"无法读取合同内容：{str(e)}"]}), 500

        # 确定搜索目录
        search_dir = BASE_DIR
        if line_name:
            line_dir = os.path.join(BASE_DIR, line_name)
            if os.path.exists(line_dir) and os.path.isdir(line_dir):
                search_dir = line_dir
                logger.info(f"使用指定条线目录：{line_dir}")
            else:
                logger.info(f"未找到指定条线目录，使用默认目录：{BASE_DIR}")

        # 查找同类标准合同
        ext = os.path.splitext(temp_path)[1].lower()
        standard_files = []
        for root, _, files in os.walk(search_dir):
            for f in files:
                f_ext = os.path.splitext(f)[1].lower()
                f_path = os.path.join(root, f)
                if f_ext == ext:
                    standard_files.append(f_path)

        if not standard_files:
            logger.warning(f"未找到{ext}格式的标准合同")
            return jsonify({"success": False, "errors": [f"未找到{ext}格式的标准合同"]}), 404

        # 匹配最相似的标准合同
        new_prefix = new_content[:100].strip()
        best_match = None
        best_sim = 0.0
        for std_path in standard_files:
            try:
                std_content = read_file_by_extension(std_path)
                std_prefix = std_content[:100].strip()
                sim = calculate_text_similarity(new_prefix, std_prefix)
                if sim > best_sim:
                    best_sim = sim
                    best_match = std_path
            except Exception as e:
                logger.warning(f"跳过异常标准合同：{std_path}, 错误：{str(e)}")

        if not best_match or best_sim < 0.0001:
            logger.warning(f"未找到匹配的标准合同（最高相似度：{best_sim:.2f}）")
            return jsonify({"success": False, "errors": [f"未找到匹配的标准合同（相似度：{best_sim:.2f}）"]}), 404

        # 执行对比
        logger.info(f"匹配到标准合同：{best_match}（相似度：{best_sim:.2f}）")
        standard_content = read_file_by_extension(best_match)
        errors = compare_contracts(new_content, standard_content)

        # 整理结果格式
        result = {
            "success": len(errors) == 0,
            "errors": []
        }

        for error_key, error_info in errors.items():
            result["errors"].append({
                "错误类型": error_info["错误类型"],
                "具体差异": error_info["具体差异"]
            })

        logger.info(f"合同对比完成，发现{len(errors)}个错误")
        return jsonify(result)

    except Exception as e:
        logger.error(f"合同对比失败：{str(e)}", exc_info=True)
        return jsonify({"success": False, "errors": [f"服务器处理失败：{str(e)}"]}), 500


if __name__ == '__main__':
    logger.info(f"基础目录：{os.path.abspath(BASE_DIR)}")
    if os.path.exists(BASE_DIR):
        logger.info(f"基础目录中的文件：{os.listdir(BASE_DIR)}")
    else:
        logger.warning(f"基础目录不存在：{BASE_DIR}")

    app.run(host='0.0.0.0', port=5000, debug=True)