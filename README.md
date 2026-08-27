# WordAutoFormat(自动将图片和PDF排版到Word)

该项目通过将图片和PDF文件自动排版到Word文档中，支持JPG、JPEG、PNG、BMP、PDF等多种文件格式，自动检测图片方向并设置A4纸张横竖版，保持1厘米安全白边防止打印机裁切，最终生成的Word文档以“打印排版输出_PartX.docx”格式保存在项目根目录下。

主要实现是通过PyMuPDF解析PDF、Pillow读取图片、python-docx生成Word文档，每500页自动分卷保存，防止Word内存崩溃。

## 目录结构

```text
project/
├── workprint/               # 输入文件目录：运行前将图片和PDF手动放入此目录
│   ├── .gitkeep             # 占位文件，保证空目录可被git跟踪
│   └── ...                  # 你的图片和PDF（不会被提交到git）
├── WordAutoFormat.py        # 主程序入口
├── README.md                # 项目说明文件
├── requirements.txt         # 依赖项列表
└── LICENSE                  # 许可证文件
```

## 安装

#### 使用虚拟环境（推荐）
```bash
# 克隆储存库
git clone https://github.com/Sean-Wang7272/WordAutoFormat.git
# 打开目录
cd WordAutoFormat
# 创建名为 myenv 的虚拟环境
python -m venv myenv
# 激活虚拟环境。在终端或命令提示符中运行以下命令：
# 对于 Windows：
.\myenv\Scripts\activate
# 对于 macOS/Linux：
source myenv/bin/activate
# 安装依赖
pip install -r requirements.txt
```
#### 使用本机环境（不推荐）
```bash
# 克隆储存库
git clone https://github.com/Sean-Wang7272/WordAutoFormat.git
# 打开目录
cd WordAutoFormat
# 安装依赖
pip install -r requirements.txt
```

> 注意：安装完成后请保持终端窗口打开，直接按下方“使用方法”放入文件并运行脚本。若中途关闭了终端，运行前需重新激活虚拟环境（本机环境可跳过激活）。

## 使用方法

### 第一步：放入待处理文件

将需要处理的图片（JPG、JPEG、PNG、BMP）和 PDF 文件放入项目根目录下的 `workprint` 文件夹（若 clone 后没有该文件夹，手动新建一个名为 `workprint` 的文件夹即可）。

### 第二步：运行脚本

沿用安装时保持打开的终端，在项目根目录运行（若已关闭终端或新开终端，需先重新激活虚拟环境；本机环境可跳过激活）：

```bash
python WordAutoFormat.py
```

### 第三步：查看输出结果

处理完成后，生成的 Word 文档以 `打印排版输出_PartX.docx` 命名，保存在项目根目录下：

- `打印排版输出_Part1.docx`：第 1~500 页
- `打印排版输出_Part2.docx`：第 501~1000 页
- 每 500 页自动分卷，防止 Word 内存崩溃

## 配置选项

在 `WordAutoFormat.py` 中可以修改以下参数：

- `A4_W, A4_H`: A4纸张尺寸（厘米）
- `SAFE_MARGIN`: 安全边距（厘米）
- `BATCH_SIZE`: 每批处理的页数
- `data_dir`: 输入文件目录，默认为项目根目录下的 `workprint`
- `output_prefix`: 输出文件前缀

## 参考

PDF解析使用 [PyMuPDF](https://pymupdf.readthedocs.io/)
