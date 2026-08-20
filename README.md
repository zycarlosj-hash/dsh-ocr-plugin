# dsh-ocr-plugin

一个用小米 **MiMo-V2.5** 视觉模型做批量文字识别（OCR）的独立 Python 脚本。

> 名字里的 "dsh" 来自它最初在 DeepSeek Harness 环境里的使用场景，但它本身是**独立脚本、不依赖任何特定平台**。

## 能做什么

- 输入 **图片 / 扫描件 PDF / 含图 Word 文档**，输出文字（表格转 Markdown）
- PDF 有隐藏文字层 → 直接抽文字（零误差、零 OCR 成本）
- PDF 纯扫描 / 图片 → 交给 MiMo-V2.5 识别，**抽原图、绝不压缩**
- 多页并发、默认关思考省 token、每页独立容错

## 为什么这样做

- 很多"扫描件"其实自带隐藏文字层，直接抽文字比 OCR 快且准；
- 视觉模型普遍有图片总像素上限，抽原图（不重压）才能保住小字和数字；
- 识图不需要推理，关掉 thinking 能省大量 token。

## 前置条件

1. Python 3.8+
2. PyMuPDF（仅 PDF 输入需要）：`pip install pymupdf`
3. 小米 MiMo 的 API key：到 <https://mimo.mi.com> 注册领取

## 配置 API key（三选一）

```bash
# 方式一：命令行参数
python mimo_ocr.py 图.png --api-key sk-xxxx

# 方式二：环境变量
export XIAOMI_API_KEY=sk-xxxx    # Linux / macOS
set XIAOMI_API_KEY=sk-xxxx       # Windows cmd

# 方式三：写进 ~/.dsh/.credentials.yaml（可选兜底，仅 DSH 用户用）
# XIAOMI_API_KEY: sk-xxxx
```

## 用法

```bash
python mimo_ocr.py 图.png                          # 单图，输出到 stdout
python mimo_ocr.py 扫描件.pdf --output 结果.md      # PDF 逐页识别
python mimo_ocr.py 文档.docx --output 结果.md       # DOCX：文字直读 + 图片 OCR
python mimo_ocr.py 扫描件.pdf --parallel 4          # 4 页并发
python mimo_ocr.py 图.png --proofread               # 两遍识别（初稿+校对）
python mimo_ocr.py 图.jpg --json-schema             # 结构化输出
```

完整参数见 `python mimo_ocr.py --help`。

## 工作原理（简版）

1. 判断输入类型（图片 / PDF / DOCX）
2. PDF/DOCX 先查文字层，有就直接读；没有才把嵌入图片抽出来（原尺寸）
3. 图片 → base64 → POST 到 MiMo 的 OpenAI 兼容接口（默认关思考）
4. 结果按顺序拼成 Markdown

## 已知限制

- 纯矢量 PDF（无嵌入图、无文字层）回退到 250 DPI 渲染后再识别
- DOCX 里的表格结构会摊平；图片位置用占位符 `【图片N：见文末「图片N」】` 标注，识别结果统一放文末
- 密集小字图仍有少量 OCR 错字，质量优先时加 `--proofread`（同一模型两遍，收益有限）

## License

[MIT](LICENSE)
