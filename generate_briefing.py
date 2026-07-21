import os
import json
import time
import re
from openai import OpenAI
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn


# 模块 1：文档加载与预处理

def read_document(file_path):
    """读取本地文本文件内容"""
    if not os.path.exists(file_path):
        print(f" × 错误：找不到文件 '{file_path}'，请检查路径。")
        return None
    try:
        with open(file_path, 'r', encoding='utf-8') as file:
            return file.read()
    except Exception as e:
        print(f" × 读取文件发生错误: {e}")
        return None

def remove_references(text):
    """参考文献定位"""
    if not text:
        return text
        
    # 把整篇文章按行切开
    lines = text.split('\n')
    keywords = ["references", "bibliography", "参考文献", "acknowledgments"]
    
    # 从最后一行开始，倒着往前逐行扫描
    for i in range(len(lines) - 1, -1, -1):
        # 把这一行的前后空格、隐藏字符都洗掉，并全部转成小写
        clean_line = lines[i].strip().lower()
        
        # 智能判断：如果这一行包含了关键词，并且这一行的总长度很短（小于30个字符，说明它是个标题而不是正文长句）
        for kw in keywords:
            if kw in clean_line and len(clean_line) < 30:
                print(f"成功定位到尾部路标标题: '{lines[i].strip()}'")
                # 保留从开头到这行之前的所有文本
                return '\n'.join(lines[:i])
                
    print("未找到明确的参考文献路标，保留全文处理。")
    return text

def chunk_text(text, max_chunk_size=1500, overlap_size=100):
    """将长文本切分为带有重叠区的段落块"""
    if not text: return []
    paragraphs = text.split('\n\n')
    chunks = []
    current_chunk = ""

    for para in paragraphs:
        para = para.strip()
        if not para: continue
        if len(current_chunk) + len(para) > max_chunk_size and current_chunk:
            chunks.append(current_chunk.strip())
            if overlap_size > 0 and len(current_chunk) > overlap_size:
                current_chunk = current_chunk[-overlap_size:] + "\n\n" + para
            else:
                current_chunk = para
        else:
            current_chunk = current_chunk + "\n\n" + para if current_chunk else para

    if current_chunk: chunks.append(current_chunk.strip())
    return chunks


# 模块 2：LLM 智能信息提取


def extract_info_with_deepseek(text_chunks, api_key):
    """利用 DeepSeek-Pro 提取信息，并加入 Markdown 清洗机制"""
    full_text = "\n\n".join(text_chunks)
    
    client = OpenAI(
        api_key=api_key,
        base_url="https://api.deepseek.com",
        timeout=60.0  
    )
    
    #让大模型根据PPT容器大小，自动提炼高含金量、精准字数的双语文本
    system_prompt = """
    You are an expert technical presenter. Extract key data from the paper for a widescreen PPT.

    CRITICAL RULES:
    1. MUST be Bilingual: "中文核心解释 (English Key Term)". DO NOT drop English terms.
    2. Keep points substantive but concise (about 25-35 characters per point). 

    DATA REQUIREMENTS:
    1. efficiency_goal: Define the 1000x efficiency improvement. MUST incorporate the core metric 'Intelligence per Joule' (每焦耳智能) and briefly explain it.
    2. layers: Section 2.2. Extract EXACTLY 3 technical features for Hardware, Algorithm, Application. Format strictly as "Feature1; Feature2; Feature3".
    3. timeline: Extract exactly 3 trends for short_term (2024-2029) and exactly 3 trends for long_term (2030-2035). 
       - Each item MUST start strictly with a 4-digit year.
       - Format: "YYYY: 中文解释 (English Term)"
       - Example: "2025: 异构加速节点集成 (Heterogeneous Integration)"

    JSON Schema:
    {
        "efficiency_goal": "",
        "layers": {"hardware": "", "algorithm": "", "application": ""},
        "timeline": {"short_term": [], "long_term": []}
    }
    """
    
    print("正在请求 DeepSeek-V4-Pro 进行深度分析，请稍候...")
    
    max_retries = 3
    for attempt in range(max_retries):
        try:
            response = client.chat.completions.create(
                model="deepseek-v4-pro",  # 指定调用Deepseek v4 Pro 模型
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": full_text}
                ],
                
                temperature=0.1, #调整temperature使输出内容更为客观
                 
            )
            
            # 获取大模型的原始输出并去掉首尾空格
            result_text = response.choices[0].message.content.strip()
            
            #手动清洗掉 Pro 模型喜欢加的 Markdown 外壳
            if result_text.startswith("```json"):
                result_text = result_text[7:]  # 砍掉开头的 ```json
            elif result_text.startswith("```"):
                result_text = result_text[3:]  # 砍掉开头的 ```
                
            if result_text.endswith("```"):
                result_text = result_text[:-3] # 砍掉结尾的 ```
                
            result_text = result_text.strip() # 再次清理多余换行
            
            parsed_json = json.loads(result_text)
            
            token_stats = {
                "prompt_tokens": response.usage.prompt_tokens,
                "completion_tokens": response.usage.completion_tokens,
                "total_tokens": response.usage.total_tokens
            }
            return parsed_json, token_stats
            
        except json.JSONDecodeError as e:
            print(f"第 {attempt + 1} 次解析 JSON 失败。大模型实际吐出的是:\n{result_text}")
            if attempt < max_retries - 1:
                print("正在等待 3 秒后重新尝试...")
                time.sleep(3)
            else:
                return None, None
        except Exception as e:
            print(f"第 {attempt + 1} 次请求失败: {e}")
            if attempt < max_retries - 1:
                print("正在等待 3 秒后重新尝试...")
                time.sleep(3)
            else:
                return None, None
                
    return None, None


# 模块 3：自动化 infograph 生成 (PPT)

def add_clean_paragraph(tf, text, size=13, bold=False, color=RGBColor(51, 65, 85), space_after=12):
    """辅助工具：生成高精度的西文+东亚复合字族文本段落，防止退化为系统默认丑陋字体"""
    if len(tf.text) == 0 and len(tf.paragraphs) == 1:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.space_after = Pt(space_after)
    p.line_spacing = 1.2
    
    run = p.add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    
    #将字体改为微软雅黑
    try:
        rPr = run.font._element.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    except Exception:
        pass
    return p


def add_smart_text(tf, text, max_size=16, min_size=10):
    """根据文本长度自动调整字号，防止溢出"""
    weight = sum(2 if '\u4e00' <= c <= '\u9fff' else 1 for c in text)
    if weight < 80: current_size = max_size
    elif weight < 150: current_size = max_size - 2
    elif weight < 250: current_size = max_size - 4
    else: current_size = min_size
    
    # 判断：如果文本框完全是空的，用默认的第一行；如果已经有字了，必须新建一行
    if len(tf.text) == 0 and len(tf.paragraphs) == 1:
        p = tf.paragraphs[0]
    else:
        p = tf.add_paragraph()
    p.space_after = Pt(current_size * 0.5)
    run = p.add_run()
    run.text = text
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(current_size)
    run.font.color.rgb = RGBColor(203, 213, 225)
    try:
        rFonts = run.font._element.get_or_add_rPr().get_or_add_rFonts()
        rFonts.set(qn('w:eastAsia'), 'Microsoft YaHei')
    except: pass
    return p

def generate_ppt_briefing(data, output_filename="briefing.pptx"):
    print(f"正在生成PPT...")
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    def apply_pro_bg(slide):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
        bg.fill.solid(); bg.fill.fore_color.rgb = RGBColor(15, 23, 42); bg.line.color.rgb = RGBColor(15, 23, 42)
        return slide

    #第一页：封面
    slide1 = apply_pro_bg(prs.slides.add_slide(blank_layout))
    strip = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.5), Inches(0.1), Inches(3.0))
    strip.fill.solid(); strip.fill.fore_color.rgb = RGBColor(14, 165, 233); strip.line.color.rgb = RGBColor(14, 165, 233)
    
    tf_t = slide1.shapes.add_textbox(Inches(1.2), Inches(1.5), Inches(11), Inches(2)).text_frame
    add_clean_paragraph(tf_t, "AI+HW 2035: Shaping the Next Decade", size=38, bold=True, color=RGBColor(255,255,255))
    add_clean_paragraph(tf_t, "自动化与智能化技术白皮书深度提炼", size=18, color=RGBColor(14, 165, 233))

    def_box = slide1.shapes.add_textbox(Inches(1.2), Inches(4.5), Inches(11), Inches(2.5)).text_frame
    def_box.word_wrap = True
    add_clean_paragraph(def_box, "🎯 1000x 效率核心定义:", size=16, bold=True, color=RGBColor(241, 245, 249))
    add_smart_text(def_box, data.get('efficiency_goal', ''), max_size=16)

    #第二页：三大层级
    slide2 = apply_pro_bg(prs.slides.add_slide(blank_layout))
    add_clean_paragraph(slide2.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(11.5), Inches(0.8)).text_frame, 
                       "2.2 节：层级架构与关键特征分析", size=26, bold=True, color=RGBColor(255,255,255))

    layers_config = [("hardware", "⚙️ Hardware / 硬件层", RGBColor(14, 165, 233), 0),
                     ("algorithm", "🧠 Algorithm / 算法层", RGBColor(99, 102, 241), 1),
                     ("application", "🌐 Application / 应用层", RGBColor(16, 185, 129), 2)]
    
    for key, name, color, idx in layers_config:
        x = Inches(0.8) + idx * Inches(4.0)
        card = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(1.5), Inches(3.7), Inches(5.2))
        card.fill.solid(); card.fill.fore_color.rgb = RGBColor(30, 41, 59); card.line.color.rgb = color
        
        h_tf = slide2.shapes.add_textbox(x, Inches(1.5), Inches(3.7), Inches(0.6)).text_frame
        add_clean_paragraph(h_tf, name, size=15, bold=True, color=RGBColor(255,255,255)).alignment = PP_ALIGN.CENTER
        
        b_tf = slide2.shapes.add_textbox(x+Inches(0.2), Inches(2.2), Inches(3.3), Inches(4.2)).text_frame
        b_tf.word_wrap = True
        raw_text = data.get('layers', {}).get(key, '').replace(';', '\n').replace('；', '\n')
        for line in raw_text.split('\n'):
            line = line.strip()
            if line:
                # 保持中文和英文在同一行作为一个整体
                add_smart_text(b_tf, f"• {line}", max_size=13, min_size=10)

    #第三页：真正的物理坐标时间轴
    slide3 = apply_pro_bg(prs.slides.add_slide(blank_layout))
    add_clean_paragraph(slide3.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(11.5), Inches(0.8)).text_frame, 
                       "2024-2035 战略技术路线演进图", size=26, bold=True, color=RGBColor(255,255,255))

    # 1.画一根贯穿全屏的主时间轴
    axis_y = Inches(3.8)
    axis = slide3.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(0.5), axis_y-Inches(0.05), Inches(12.3), Inches(0.1))
    axis.fill.solid(); axis.fill.fore_color.rgb = RGBColor(71, 85, 105); axis.line.color.rgb = RGBColor(71, 85, 105)

    # 2.智能提取所有事件和年份，并按年份排序
    all_events = data.get("timeline", {}).get("short_term", []) + data.get("timeline", {}).get("long_term", [])
    parsed_events = []
    import re
    for event in all_events:
        match = re.search(r'(20\d{2})', event) # 抓取四位数的年份
        year = int(match.group(1)) if match else 2030
        clean_text = re.sub(r'^(20\d{2})[年:\s]*', '', event).strip() # 把文字里的年份剥离
        parsed_events.append((year, clean_text))
    
    parsed_events.sort(key=lambda x: x[0]) # 严格按照时间先后排序

    # 3.根据真实年份，在屏幕上按比例分配坐标 (物理挂载)
    min_yr, max_yr = 2024, 2035
    x_start, x_end = Inches(1.5), Inches(11.5)
    
    for i, (year, text) in enumerate(parsed_events):
        # 核心算法：算出这个年份在屏幕上的绝对X坐标位置
        ratio = (year - min_yr) / max(1, (max_yr - min_yr)) 
        x_pos = x_start + ratio * (x_end - x_start)

        # 决定是挂在轴的上方还是下方 (上下交错分布防止拥挤)
        is_top = (i % 2 == 0)
        color = RGBColor(14, 165, 233) if year < 2030 else RGBColor(139, 92, 246) # 2030前用蓝色，之后用紫色

        # 画时间节点圆点
        dot = slide3.shapes.add_shape(MSO_SHAPE.OVAL, x_pos - Inches(0.1), axis_y - Inches(0.1), Inches(0.2), Inches(0.2))
        dot.fill.solid(); dot.fill.fore_color.rgb = color; dot.line.color.rgb = RGBColor(255, 255, 255)

        # 写上具体的年份
        yr_y = axis_y + Inches(0.15) if is_top else axis_y - Inches(0.4)
        yr_tf = slide3.shapes.add_textbox(x_pos - Inches(0.5), yr_y, Inches(1.0), Inches(0.3)).text_frame
        add_clean_paragraph(yr_tf, str(year), size=14, bold=True, color=color).alignment = PP_ALIGN.CENTER

        # 将无边框文本框替换为“带边框的圆角矩形卡片”，收紧宽度防重叠
        box_y = Inches(1.6) if is_top else Inches(4.6)
        box = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x_pos - Inches(1.0), box_y, Inches(2.0), Inches(1.7))
        
        # 为卡片设置统一暗色背景，边框颜色跟随时间节点颜色
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor(30, 41, 59) 
        box.line.color.rgb = color 
        
        box.text_frame.word_wrap = True
        box.text_frame.clear() # 清空初始段落防止多出空行
        
        # 文本同样进行括号换行处理
        formatted_text = text.replace('(', '\n(').replace('（', '\n（')
        add_smart_text(box.text_frame, formatted_text, max_size=12, min_size=10)

        # 调整连接线坐标，精准连接卡片边缘和时间轴圆点，颜色同步
        conn_y = Inches(3.3) if is_top else Inches(3.9)
        conn_h = Inches(0.4) if is_top else Inches(0.7)
        connector = slide3.shapes.add_shape(MSO_SHAPE.RECTANGLE, x_pos - Inches(0.01), conn_y, Inches(0.02), conn_h)
        connector.fill.solid(); connector.fill.fore_color.rgb = color

    import os
    prs.save(output_filename)
    print(f"√  PPT 已生成！文件保存位置: {os.path.abspath(output_filename)}")


# 实际运行代码 (主程序入口)

if __name__ == "__main__":
    my_paper_file = "AI_HW_2035.txt" 
    MY_DEEPSEEK_KEY = "My-Deepseek-key"  # 在此处替换填入你自己的Deepseek api Key
    
    print(f"开始处理文件: {my_paper_file}")
    
    # 模块 1 执行流程
    document_text = read_document(my_paper_file)
    if document_text:
        # 先清洗尾部冗余，再切块
        clean_text = remove_references(document_text)
        text_chunks = chunk_text(clean_text, max_chunk_size=1500, overlap_size=100)
        print(f"√ 文档加载且清洗完成，最终保留了 {len(text_chunks)} 个文本块。")
        
        # 模块 2 执行流程
        extracted_data, token_stats = extract_info_with_deepseek(text_chunks, MY_DEEPSEEK_KEY)
        
        if extracted_data:
            print("\n  成功，提取的数据如下：")
            print(json.dumps(extracted_data, indent=4, ensure_ascii=False))
            
            #查看token消耗情况
            print("\n [Token 消耗报告]")
            print(f"  - 输入消耗: {token_stats['prompt_tokens']} tokens")
            print(f"  - 输出消耗: {token_stats['completion_tokens']} tokens")
            print(f"  - 总计消耗: {token_stats['total_tokens']} tokens")
            
            #模块 3 启动
            generate_ppt_briefing(extracted_data, "briefing.pptx")
            
            print("\n√ ppt简报已生成完毕，运行结束。")
