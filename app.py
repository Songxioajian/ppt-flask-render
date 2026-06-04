import re
import requests
import os
from io import BytesIO
from flask import Flask, request, jsonify, send_from_directory
from pptx import Presentation
import uuid

app = Flask(__name__)

# ====================== 【配置】 ======================
TEMPLATE_PATH = "template.pptx"
DIFY_DOMAIN = "http://ai.qiyuesuo.cn"
SAVE_FOLDER = "ppts"
HOST = "http://127.0.0.1:5001"
# ======================================================

os.makedirs(SAVE_FOLDER, exist_ok=True)

# ====================== 解析 Markdown ======================
def parse_ppt_markdown(md_text):
    data = {
        "page_title": "", "demand_scenario": "",
        "item_heading_1": "", "item_text_1": "",
        "item_heading_2": "", "item_text_2": "",
        "item_heading_3": "", "item_text_3": "",
        "image_top": None, "image_bottom": None
    }

    title_res = re.search(r"^\s*#\s+(.+?)\s*$", md_text, re.MULTILINE)
    if title_res:
        data["page_title"] = title_res.group(1).strip()

    scene_pat = r"##\s*需求应用场景\s*\n([\s\S]+?)(?=\n##\s|$)"
    scene_res = re.search(scene_pat, md_text)
    if scene_res:
        data["demand_scenario"] = scene_res.group(1).strip()

    func_pat = r"##\s*功能说明\s*\n([\s\S]+?)(?=\n##\s|$)"
    func_res = re.search(func_pat, md_text)
    func_text = func_res.group(1) if func_res else ""
    items = re.findall(r"###\s*(.+?)\s*\n([\s\S]+?)(?=\n###\s|$)", func_text)

    for idx, (h, t) in enumerate(items[:3]):
        data[f"item_heading_{idx+1}"] = h.strip()
        data[f"item_text_{idx+1}"] = t.strip()

    def img(sec):
        pat = rf"##\s*{sec}\s*\n!\[.*?\]\((.+?)\)"
        m = re.search(pat, md_text)
        return m.group(1) if m else None
    data["image_top"] = img("配置展示图")
    data["image_bottom"] = img("实际实现效果图")
    return data

# ====================== 替换文本（原版有效） ======================
def replace(shape, key, value):
    if not shape.has_text_frame:
        return
    tar = f"{{{{{key}}}}}"
    for p in shape.text_frame.paragraphs:
        for r in p.runs:
            if tar in r.text:
                r.text = r.text.replace(tar, str(value))

# ====================== 下载图片 ======================
def fetch_img(url):
    if not url or url == "无配图链接":
        return None
    try:
        r = requests.get(DIFY_DOMAIN + url, headers={"User-Agent": "Mozilla/5.0"}, timeout=10)
        r.raise_for_status()
        return BytesIO(r.content)
    except:
        return None

# ====================== 分页 ======================
def split_pages(md):
    md = md.replace("\r\n", "\n")
    return [b.strip() for b in re.split(r"\n+\-{3,}\n+", md) if b.strip()]

# ====================== 【核心接口】生成PPT ======================
@app.route("/generate", methods=["POST"])
def generate():
    try:
        markdown = request.data.decode("utf-8")
        pages = split_pages(markdown)
        total = len(pages)

        # 每次都重新加载模板，生成一页，保存后合并 —— 100% 有效
        prs = None
        for i, content in enumerate(pages):
            data = parse_ppt_markdown(content)
            # 关键：每次都重新加载模板，保证占位符完整
            temp_prs = Presentation(TEMPLATE_PATH)
            slide = temp_prs.slides[0]

            # 你原版有效替换逻辑
            for shp in slide.shapes:
                if shp.has_text_frame:
                    for k, v in data.items():
                        if not k.startswith("image"):
                            replace(shp, k, v or "")

            t_box, b_box = None, None
            for s in slide.shapes:
                if s.has_text_frame:
                    if "{{image_top}}" in s.text: t_box = s
                    if "{{image_bottom}}" in s.text: b_box = s

            if t_box:
                img = fetch_img(data["image_top"])
                if img:
                    t_box.text = ""
                    slide.shapes.add_picture(img, t_box.left, t_box.top, t_box.width, t_box.height)
            if b_box:
                img = fetch_img(data["image_bottom"])
                if img:
                    b_box.text = ""
                    slide.shapes.add_picture(img, b_box.left, b_box.top, b_box.width, b_box.height)

            if i == 0:
                prs = temp_prs
            else:
                # 把新生成的页加到总PPT里
                prs.slides.add_slide(slide.slide_layout)
                target_slide = prs.slides[-1]
                for shp in slide.shapes:
                    target_slide.shapes._spTree.append(shp.element)

        filename = f"{uuid.uuid4()}.pptx"
        save_path = os.path.join(SAVE_FOLDER, filename)
        prs.save(save_path)

        return jsonify({
            "code": 200,
            "download_url": f"{HOST}/ppts/{filename}",
            "msg": f"生成成功，共{total}页"
        })

    except Exception as e:
        return jsonify({"code": 500, "msg": str(e)}), 500

@app.route("/ppts/<filename>")
def get_ppts(filename):
    return send_from_directory(SAVE_FOLDER, filename, as_attachment=True)

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)