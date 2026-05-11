# WordAutoFormat

一个自动将图片和PDF文件排版到Word文档中的Python工具。

## 功能特点

- 支持多种文件格式：JPG、JPEG、PNG、BMP、PDF
- 自动检测图片方向并设置A4纸张横竖版
- 智能分页：每500页自动分卷保存，防止Word内存崩溃
- 保持1厘米安全白边，防止打印机裁切
- 等比缩放图片，确保最佳显示效果

## 安装依赖

### 方法1：使用requirements.txt（推荐）
```bash
pip install -r requirements.txt
```

### 方法2：手动安装
```bash
pip install pymupdf python-docx pillow
```

## 使用方法

1. 首先创建数据目录（如果不存在）：
   ```bash
   mkdir -p data/workprint
   ```
2. 将需要处理的图片和PDF文件放入 `data/workprint` 目录
2. 运行脚本：
   ```bash
   python WordAutoFormat.py
   ```
3. 生成的Word文档将以 `打印排版输出_PartX.docx` 格式保存

## 配置选项

在脚本中可以修改以下参数：
- `A4_W, A4_H`: A4纸张尺寸（厘米）
- `SAFE_MARGIN`: 安全边距（厘米）
- `BATCH_SIZE`: 每批处理的页数
- `data_dir`: 输入文件目录
- `output_prefix`: 输出文件前缀

## 注意事项

- 确保输入文件格式正确
- PDF处理需要较高内存，大文件建议分批处理
- 生成的Word文档使用A4纸张标准