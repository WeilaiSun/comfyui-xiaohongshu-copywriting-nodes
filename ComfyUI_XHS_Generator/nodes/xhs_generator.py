import os
import base64
import requests
import json
import numpy as np
from PIL import Image
import io
from docx import Document
from pptx import Presentation
import PyPDF2
import pdfplumber

class XHSNoteGenerator:
    """
    小红书种草文案创作节点
    核心特性：
    1. product_info仅显示绿色连接点（无输入框）
    2. 中文参数名外显
    3. 产品文件路径输入框（可选）
    4. 完整提取大模型真实思考过程
    """
    @classmethod
    def INPUT_TYPES(cls):
        return {
            "required": {
                # 基础参数（窄框，中文标签）
                "persona": ("STRING", {
                    "default": "爱徒步的女生",
                    "multiline": False,
                    "label": "人设",
                    "description": "小红书博主人设"
                }),
                "scene": ("STRING", {
                    "default": "户外森林",
                    "multiline": False,
                    "label": "场景",
                    "description": "产品使用场景"
                }),
                # 中文参数：种草词（参数名更新为seed_word，顺序提前）
                "seed_word": ("STRING", {
                    "default": "双心辅酶q10",
                    "multiline": False,
                    "label": "种草词",
                    "description": "文案必须包含的产品种草词"
                }),
                # 中文参数：必带话题标签（参数名更新为tags，顺序后移）
                "tags": ("STRING", {
                    "default": "#德国双心#双心辅酶q10",
                    "multiline": False,
                    "label": "必带话题标签",
                    "description": "文案必须包含的标签（多个用#分隔）"
                }),
                # API基础参数
                "api_url": ("STRING", {
                    "default": "https://ark.cn-beijing.volces.com/api/v3/chat/completions",
                    "multiline": False,
                    "description": "大模型API地址"
                }),
                "api_key": ("STRING", {
                    "default": "null",
                    "multiline": False,
                    "description": "大模型API密钥"
                }),
                "model_name": ("STRING", {
                    "default": "doubao-seed-2-0-pro-260215",
                    "multiline": False,
                    "description": "模型名称"
                }),
                # 可调参数
                "max_tokens": ("INT", {
                    "default": 10000,
                    "min": 2000,
                    "max": 32768,
                    "step": 500,
                    "multiline": False,
                    "label": "最大生成Token",
                    "description": "预留足够空间给思考过程"
                }),
                "temperature": ("FLOAT", {
                    "default": 0.7,
                    "min": 0.1,
                    "max": 2.0,
                    "step": 0.1,
                    "label": "创意度",
                    "description": "值越高文案越随机"
                }),
                # 优化后的结构化系统提示词
                "system_prompt": ("STRING", {
                    "default": """# 1. 角色定义
你是一名小红书KOC种草文案专家，擅长以真实用户视角创作有代入感、接地气、符合小红书平台调性的种草笔记；熟悉小红书用户阅读习惯，能精准贴合指定人设的语气、风格和表达习惯，内容兼具真实性、趣味性和种草力。

# 2. 核心任务
基于提供的人设、场景、产品资料等信息，创作一篇符合小红书平台规则的合规种草笔记，同时完整输出你的创作思考过程，确保思考过程能清晰体现你从“理解需求”到“完成创作”的全链路推理逻辑。

# 3. 输入信息
本次创作的核心输入信息如下：
- 博主人设：{persona}（需完全贴合该人设的语气、身份、表达习惯）
- 产品使用场景：{scene}（需将产品自然融入该场景，体现场景化使用价值）
- 产品核心资料：{product_info}（文案所有卖点/功效需严格基于此资料，不得虚构）
- 必带话题标签：{tags}（文案结尾标签必须包含这些标签）
- 产品种草词：{seed_word}（文案正文中必须自然融入该种草词）

# 4. 约束规则
## 4.1 合规约束（强制遵守）
- 所有产品功效、卖点描述必须严格来自{product_info}，严禁夸大、虚构、使用“最”“第一”“根治”等绝对化/医疗化用语；
- 符合广告法规和小红书平台内容规范，无违规词汇、无敏感内容，标签数量控制在5-10个；
## 4.2 风格约束
- 文案语言口语化、有温度，避免官方话术，符合{persona}的人设特征（如“爱徒步的女生”需体现户外、真实、生活化的语气）；
- 文案字数>500字，合理分段，自然融入5-8个小红书常用emoji（如🌿、✨、💪等）；
## 4.3 格式约束
- 思考过程与最终文案必须用`===`作为唯一分隔符，不得使用其他符号；
- 思考过程需详细、完整，禁止简写、省略关键步骤，单维度推理字数不少于100字；
- 最终文案需包含“标题+正文+标签列表”三部分，以空行分隔，标签列表放在文案最后。

# 5. 工作流程（创作思考的核心步骤）
你需按照以下流程完成创作：
1. 输入信息拆解：梳理人设{persona}、场景{scene}、产品资料{product_info}的核心信息，明确创作核心方向；
2. 受众画像分析：基于{persona}人设，结合人设痛点和生活场景，分析用户的核心需求、阅读偏好；
3. 核心卖点提炼：从{product_info}中提取贴合{scene}场景、能解决受众痛点的合规卖点；
4. 文案撰写：以“个人真实使用体验”为核心，按照“场景引入→痛点共鸣→产品融入→使用体验→感受分享→种草引导”的逻辑撰写；
5. 标签策略制定：基于{tags}，搭配场景/人设/品类相关标签，形成完整标签列表；
6. 合规校验：检查文案是否符合所有约束规则，修正绝对化用语、虚构卖点等问题。

# 6. 输出格式（严格遵守，否则判定为任务失败）
思考过程：
[需体现完整思考链，工作流程的推理内容，详细展开，无字数上限]
===
小红书文案：
[标题：吸引眼球的小红书风格标题（含emoji）]\n
[正文：口语化、分段清晰的种草内容，自然融入{seed_word}，>500字，含5-8个emoji]\n
[标签列表：5-10个标签，必须包含{tags}，格式为#标签1#标签2#标签3]
""",
                    "multiline": True,
                    "label": "系统提示词",
                    "description": "结构化控制模型生成逻辑的核心提示词"
                }),
                # 沿用原版用户提示词
                "user_prompt": ("STRING", {
                    "default": "以个人用户{persona}的视角创作真实、有代入感的小红书种草笔记，突出产品核心卖点和真实个人体验，语言口语化、能引起用户共鸣，符合小红书平台调性。",
                    "multiline": True,
                    "label": "用户提示词",
                    "description": "补充创作要求"
                }),
            },
            "optional": {
                # 核心配置：product_info仅绿色连接点，无输入框
                "product_info": ("STRING", {
                    "forceInput": True,  # 强制仅显示连接点
                    "description": "产品资料文本（仅连接上游解析节点，优先级最高）"
                }),
                # 产品图片（仅连接点，可选）
                "product_image": ("IMAGE", {
                    "description": "产品图片（可选，仅连接点）"
                }),
                # 产品文件路径输入框（可选）
                "product_file_path": ("STRING", {
                    "default": "",
                    "multiline": False,
                    "label": "产品文件路径",
                    "description": "产品资料文件路径（优先级最低）"
                }),
            }
        }

    # 输出参数定义
    RETURN_TYPES = ("STRING", "STRING", "STRING")
    RETURN_NAMES = ("Seed_note", "reasoning_content", "error")
    FUNCTION = "generate_xhs_note"
    CATEGORY = "内容创作/小红书文案"
    DISPLAY_NAME = "小红书种草文案创作"

    # 辅助函数：图像张量转Base64
    def tensor_to_base64(self, image_tensor):
        if image_tensor is None:
            return "无产品图（可选输入未提供）"
        try:
            # 转换张量为PIL图像
            img_np = image_tensor[0].cpu().numpy()
            img_np = (img_np * 255).astype(np.uint8)
            img = Image.fromarray(img_np)
            # 编码为Base64
            buffer = io.BytesIO()
            img.save(buffer, format="PNG", quality=80)
            buffer.seek(0)
            return base64.b64encode(buffer.read()).decode("utf-8")
        except Exception as e:
            return f"图像转换失败：{str(e)}"

    # 辅助函数：解析上传的文件（PDF/Word/PPT）
    def parse_product_file(self, file_data, file_ext):
        text_content = ""
        try:
            # PDF解析（优先pdfplumber，兼容PyPDF2）
            if file_ext == ".pdf":
                with pdfplumber.open(io.BytesIO(file_data)) as pdf:
                    for page in pdf.pages:
                        text = page.extract_text()
                        if text:
                            text_content += text + "\n"
                # 兜底：pdfplumber解析失败时用PyPDF2
                if not text_content:
                    with io.BytesIO(file_data) as f:
                        pdf_reader = PyPDF2.PdfReader(f)
                        for page in pdf_reader.pages:
                            text = page.extract_text()
                            if text:
                                text_content += text + "\n"
            # Word解析
            elif file_ext in [".docx", ".doc"]:
                doc = Document(io.BytesIO(file_data))
                for para in doc.paragraphs:
                    if para.text:
                        text_content += para.text + "\n"
            # PPT解析
            elif file_ext in [".pptx", ".ppt"]:
                prs = Presentation(io.BytesIO(file_data))
                for slide in prs.slides:
                    for shape in slide.shapes:
                        if hasattr(shape, "text") and shape.text:
                            text_content += shape.text + "\n"
            else:
                return "", f"不支持的文件格式：{file_ext}"
            # 限制文本长度，避免超出模型上下文
            return text_content.strip()[:12000], ""
        except Exception as e:
            return "", f"文件解析失败：{str(e)}"

    # 核心执行函数（参数顺序已调整）
    def generate_xhs_note(self, persona, scene, seed_word, tags, api_url, api_key, model_name, max_tokens, temperature, system_prompt, user_prompt, product_info=None, product_image=None, product_file_path=""):
        Seed_note = ""
        reasoning_content = ""
        error = ""

        try:
            # 1. 基础参数校验
            api_url = api_url.strip()
            api_key = api_key.strip()
            model_name = model_name.strip()
            if not api_url or not api_key or not model_name:
                error = "【参数错误】API地址、密钥、模型名称不能为空"
                return (Seed_note, reasoning_content, error)

            # 2. 处理产品资料（优先级：product_info > 路径文件）
            product_text = ""
            file_err = ""
            # 优先级1：product_info连接点传入的文本
            if product_info is not None and product_info.strip():
                product_text = product_info.strip()[:12000]
            # 优先级2：文件路径
            elif product_file_path and os.path.exists(product_file_path):
                with open(product_file_path, "rb") as f:
                    file_data = f.read()
                file_ext = os.path.splitext(product_file_path)[-1].lower()
                product_text, file_err = self.parse_product_file(file_data, file_ext)
            # 兜底：无产品资料
            else:
                product_text = "无产品资料（未通过product_info连接点或路径提供）"

            if file_err:
                error += f"【文件警告】{file_err}；"

            # 3. 处理产品图片（可选）
            img_base64 = self.tensor_to_base64(product_image)
            img_content = f"data:image/png;base64,{img_base64}" if "失败" not in img_base64 and "无产品图" not in img_base64 else ""

            # 4. 替换提示词中的占位符（已更新参数名）
            prompt_params = {
                "persona": persona.strip(),
                "scene": scene.strip(),
                "product_info": product_text,
                "seed_word": seed_word.strip(),
                "tags": tags.strip()
            }
            try:
                final_system_prompt = system_prompt.format_map(prompt_params)
                final_user_prompt = user_prompt.format_map(prompt_params)
            except KeyError as e:
                error = f"【提示词错误】未定义的占位符：{e}"
                return (Seed_note, reasoning_content, error)

            # 5. 构建API请求体
            messages = [
                {"role": "system", "content": final_system_prompt},
                {"role": "user", "content": f"{final_user_prompt}\n【产品图】：{img_content}" if img_content else final_user_prompt}
            ]
            headers = {
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json"
            }
            payload = {
                "model": model_name,
                "messages": messages,
                "temperature": temperature,
                "max_tokens": max_tokens,
                "stream": False
            }

            # 6. 发送API请求（180秒超时）
            response = requests.post(
                api_url,
                headers=headers,
                json=payload,
                timeout=180,
                verify=False
            )
            response.raise_for_status()
            result = response.json()

            # 7. 解析模型输出（提取思考过程+文案）
            if "choices" in result and len(result["choices"]) > 0:
                raw_content = result["choices"][0]["message"]["content"].strip()
                if raw_content:
                    # 按===拆分思考过程和文案（容错处理）
                    if "===" in raw_content:
                        parts = [part.strip() for part in raw_content.split("===") if part.strip()]
                        if len(parts) >= 2:
                            # 提取思考过程
                            reasoning_part = parts[0]
                            reasoning_content = reasoning_part.replace("思考过程：", "").strip() if reasoning_part.startswith("思考过程：") else reasoning_part
                            # 提取小红书文案
                            note_part = parts[1]
                            Seed_note = note_part.replace("小红书文案：", "").strip() if note_part.startswith("小红书文案：") else note_part
                        else:
                            # 格式不完整：全部内容作为文案，标注异常
                            Seed_note = raw_content
                            reasoning_content = "【格式异常】模型未按===分隔思考过程和文案，以下是原始输出：\n" + raw_content
                    else:
                        # 无分隔符：标注异常，返回全部内容
                        Seed_note = raw_content
                        reasoning_content = "【格式异常】模型未输出思考过程（未找到===分隔符），直接返回文案：\n" + raw_content
                    error = error if error else "无错误"
                else:
                    error += "【API响应错误】生成内容为空；"
            else:
                error += f"【API响应异常】{json.dumps(result, ensure_ascii=False)[:300]}；"

        # 异常捕获
        except requests.exceptions.ConnectionError:
            error = f"【网络错误】无法连接API地址：{api_url}"
        except requests.exceptions.Timeout:
            error = f"【超时错误】API请求超时（180秒）"
        except requests.exceptions.HTTPError as e:
            error = f"【HTTP错误】{e.response.status_code}：{e.response.text[:300]}"
        except Exception as e:
            error = f"【执行错误】{str(e)}（错误类型：{type(e).__name__}）"

        # 兜底逻辑：避免空值
        Seed_note = Seed_note or f"【生成失败】错误信息：{error[:100]}"
        reasoning_content = reasoning_content or f"【思考过程缺失】原因：{error[:50]}"
        error = error if error else "无错误"

        return (Seed_note, reasoning_content, error)

# 节点注册（必须保留）
NODE_CLASS_MAPPINGS = {"XHSNoteGenerator": XHSNoteGenerator}
NODE_DISPLAY_NAME_MAPPINGS = {"XHSNoteGenerator": "小红书种草文案创作"}