import os
import io
import sys
import fitz  # PyMuPDF 库，用于处理 PDF
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from PIL import Image

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(errors='replace')

def process_images_to_word(data_dir='./workprint', output_prefix='打印排版输出'):
    # ================= 配置区 =================
    A4_W, A4_H = 21.0, 29.7  # A4 纸张标准尺寸 (厘米)
    SAFE_MARGIN = 1.0        # 1厘米安全白边，防止打印机裁切
    BATCH_SIZE = 500         # 每 500 页自动分卷，防止 Word 内存崩溃
    # ==========================================
    
    # 路径校验：目录不存在时自动创建
    os.makedirs(data_dir, exist_ok=True)

    # 筛选支持的文件格式 (忽略大小写)
    exts = ('.jpg', '.jpeg', '.png', '.bmp', '.pdf')
    files = sorted([f for f in os.listdir(data_dir) if f.lower().endswith(exts)])
    
    if not files:
        print(f"⚠️ 提示：在 '{data_dir}' 文件夹中没有找到图片或 PDF 文件。")
        return

    print(f"🚀 开始处理，共发现 {len(files)} 个原始文件，请稍候...")

    # 初始化文档状态
    doc = Document()
    pages_count = 0
    part_num = 1

    # 内部核心函数：负责单页的排版与插入
    def add_page(w_px, h_px, source):
        nonlocal doc, pages_count, part_num
        
        # 触发分卷保存逻辑
        if pages_count >= BATCH_SIZE:
            out_file = f"{output_prefix}_Part{part_num}.docx"
            doc.save(out_file)
            print(f"✅ 分卷已生成: {out_file} (包含 500 页)")
            
            # 重置环境，开始写入下一个新卷
            doc = Document()
            pages_count = 0
            part_num += 1

        # 计算比例，判断纸张方向
        is_landscape = w_px > h_px
        img_ratio = w_px / h_px

        # 分配页面节 (Section)
        if pages_count == 0:
            section = doc.sections[0]
        else:
            section = doc.add_section()
        
        # 纸张方向及可用空间设定
        if is_landscape:
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width, section.page_height = Cm(A4_H), Cm(A4_W)
            max_w, max_h = A4_H - 2 * SAFE_MARGIN, A4_W - 2 * SAFE_MARGIN
        else:
            section.orientation = WD_ORIENT.PORTRAIT
            section.page_width, section.page_height = Cm(A4_W), Cm(A4_H)
            max_w, max_h = A4_W - 2 * SAFE_MARGIN, A4_H - 2 * SAFE_MARGIN

        # 锁定页面四周的边距
        section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Cm(SAFE_MARGIN)

        # 添加段落并居中
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # 核心细节：消除 Word 默认的段后距，防止图片把光标挤到下一页产生空白页
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run()

        # 等比缩放计算：判断是以宽度还是高度作为限制基准
        target_ratio = max_w / max_h
        if img_ratio > target_ratio:
            run.add_picture(source, width=Cm(max_w))
        else:
            run.add_picture(source, height=Cm(max_h))
        
        pages_count += 1

    # 遍历处理主循环
    for filename in files:
        path = os.path.join(data_dir, filename)
        ext = os.path.splitext(filename)[1].lower()
        
        try:
            if ext == '.pdf':
                # 处理 PDF：按页拆解并在内存中渲染为图片
                with fitz.open(path) as pdf:
                    for page in pdf:
                        # dpi=200 保证 A4 打印清晰，且不会导致内存溢出
                        pix = page.get_pixmap(dpi=200)
                        stream = io.BytesIO(pix.tobytes("png"))
                        add_page(pix.width, pix.height, stream)
            else:
                # 处理普通图片
                with Image.open(path) as img:
                    add_page(img.size[0], img.size[1], path)
                    
        except Exception as e:
            print(f"🚨 处理文件 '{filename}' 时发生异常，已跳过。报错信息: {e}")

    # 循环结束后，保存最后不足 500 页的尾卷文档
    if pages_count > 0:
        final_file = f"{output_prefix}_Part{part_num}.docx"
        doc.save(final_file)
        print(f"🎉 全部排版执行完毕！最终文件：{final_file}")

if __name__ == "__main__":
    process_images_to_word()