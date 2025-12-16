# 文档和邮件智能化翻译总结系统

## 给领导的简明说明（非技术）

这套系统可以把大量邮件和文档，自动做成“可看、可查、可汇总”的中文材料：包括原文、翻译、摘要三份文件，以及一份带链接的Excel汇总表，方便快速浏览与回溯原件。

- **处理更快更稳**：系统会“分工并行”地去处理内容，同时设有“超时与自动重试”，防止因为个别大文件或网络问题把整个流程卡住。
- **邮件里的网页内容能看懂**：很多邮件正文是网页格式（HTML）。系统会把里面的样式和无关内容自动清理，只保留干净、可读的文字。
- **报表更好找不臃肿**：汇总Excel不放在每个子文件夹里，而是统一放在“输出文件夹的上一层”，并在表里放好到各结果文件的链接，既好找又不占用太多空间。
- **防止内容过大**：长文本会被自动“分段”再处理，单次处理的量被控制住；再配合超时与重试，整体流程既不堆积也不拖慢。
- **其他亮点**：
  - 自动识别并处理PDF、Word、PPT、HTML等常见格式；
  - 邮件附件也按同样标准处理，结果统一；
  - 文件名会自动清洗并限制长度，减少跨系统使用时的风险；
  - 报表支持增量更新和已处理跳过，方便断点续跑。

一个强大的文档和邮件处理系统，支持多种格式文件的智能翻译、摘要生成和结构化输出。

## 🚀 功能特性

### 📄 文档处理
- **支持格式**: PDF、DOCX、PPTX
- **OCR识别**: 自动识别图片中的文字内容
- **智能翻译**: 基于Ollama的AI翻译服务
- **结构化摘要**: 生成详细的8部分分析报告
- **批量处理**: 支持文件夹批量处理

### 📧 邮件处理
- **支持格式**: EML、PST
- **自动格式识别**: 智能识别邮件格式并统一处理
- **附件处理**: 自动处理邮件附件中的文档
- **多线程转换**: PST文件快速转换为EML格式
- **结构化输出**: 按发件人分类整理

### 🎯 核心功能
- **智能跳过**: 自动跳过已处理文件，避免重复处理
- **实时更新**: Excel报表实时更新，支持增量处理
- **进度跟踪**: 详细的处理进度和统计信息
- **多语言支持**: 中英文OCR识别
- **错误恢复**: 完善的错误处理和重试机制

## 📋 系统要求

### 基础要求
- **Python**: 3.7 或更高版本
- **操作系统**: Windows 10/11, Linux, macOS
- **内存**: 建议 4GB 以上
- **存储**: 至少 2GB 可用空间

### 外部依赖
- **Ollama**: 本地AI服务 (http://localhost:11480)
- **Tesseract OCR**: 可选，用于OCR文字识别
- **libpst**: 可选，用于PST文件处理

## 🛠️ 安装指南

### 1. 克隆项目
```bash
git clone <repository-url>
cd eml_pack9
```

### 2. 创建虚拟环境
```bash
# Windows
python -m venv .venv
.venv\Scripts\activate

# Linux/macOS
python3 -m venv .venv
source .venv/bin/activate
```

### 3. 安装依赖
```bash
pip install -r requirements.txt
```

### 4. 安装可选依赖

#### OCR支持 (推荐)
```bash
# Windows
pip install pytesseract
# 下载并安装 Tesseract OCR: https://github.com/UB-Mannheim/tesseract/wiki

# Linux
sudo apt-get install tesseract-ocr
pip install pytesseract

# macOS
brew install tesseract
pip install pytesseract
```

#### PST文件支持
```bash
# Python库方式
pip install libpst

# 或使用系统工具
# Windows (WSL)
wsl sudo apt-get install pst-utils

# Linux
sudo apt-get install pst-utils

# macOS
brew install libpst
```

### 5. 启动Ollama服务
```bash
# 安装Ollama (如果未安装)
# Windows: 下载 https://ollama.ai/download
# Linux/macOS: curl -fsSL https://ollama.ai/install.sh | sh

# 启动服务
ollama serve

# 拉取模型
ollama pull deepseek-r1:14b
```

## 🎮 使用方法

### 图形界面 (推荐)
```bash
python ui_app.py
```

### 命令行界面

#### 文档处理
```bash
# 处理文档文件夹
python main_processor.py documents --input ./documents_folder

# 处理单个文档
python main_processor.py documents --input document.pdf

# 指定输出目录
python main_processor.py documents --input ./docs --output ./results

# 强制重新处理
python main_processor.py documents --input ./docs --force
```

#### 邮件处理
```bash
# 处理EML文件夹
python main_processor.py emails --input ./emails_folder

# 处理PST文件
python main_processor.py emails --input emails.pst

# 多线程处理
python main_processor.py emails --input ./emails --jobs 4

# 保留临时文件
python main_processor.py emails --input ./emails --keep-temp
```

### 环境检查
```bash
# 检查文档处理环境
python processor_cli.py --check documents

# 检查邮件处理环境
python processor_cli.py --check emails
```

## 📁 项目结构

```
eml_pack9/
├── main_processor.py          # 主控制脚本
├── document_processor.py       # 文档处理模块
├── eml_processor_integrated.py # 集成邮件处理模块
├── integrated_email_processor.py # 邮件处理集成
├── excel_report_manager.py    # Excel报表管理器
├── pst_to_eml_converter.py    # PST转换器
├── processor_cli.py          # 命令行接口
├── ui_app.py                 # 图形界面
├── build_linux.sh            # Linux构建脚本
├── build_win.ps1             # Windows构建脚本
├── requirements.txt          # 依赖列表
├── README.md                 # 项目说明
├── SYMLINK_FIX_GUIDE.md      # 符号链接修复指南
└── OPTIMIZATION_SUMMARY.md   # 性能优化总结
```

## 🔧 配置说明

### Ollama配置
- **默认地址**: http://localhost:11480
- **默认模型**: deepseek-r1:14b
- **自定义配置**: 修改各模块中的 `OLLAMA_URL` 和 `MODEL_NAME`

### OCR配置
```python
OCR_CONFIG = {
    'preferred_engine': 'pytesseract',
    'fallback_engine': 'easyocr',
    'dpi': 300,
    'image_enhancement': True,
    'min_confidence': 60,
    'post_process': True
}
```

### 处理选项
- **强制重新处理**: `--force` 参数
- **并行线程数**: `--jobs` 参数
- **保留临时文件**: `--keep-temp` 参数
- **跳过OCR检查**: `--skip-ocr-check` 参数

## 📊 输出格式

### 文档处理输出
```
output_folder/
├── document1.md              # 原始文档
├── document1_翻译.md         # 中文翻译
├── document1_总结.md         # 分析报告
├── document2.md
├── document2_翻译.md
├── document2_总结.md
└── 文档_处理汇总表.xlsx      # Excel报表
```

### 邮件处理输出
```
output_folder/
├── sender1_output/
│   ├── mail1.md              # 邮件详情
│   ├── mail1_原文.md         # 原文
│   ├── mail1_翻译.md         # 翻译
│   ├── mail1_摘要.md         # 摘要
│   └── attachments/          # 附件
├── sender2_output/
│   └── ...
└── 邮件_处理汇总表.xlsx      # Excel报表
```

## 🚀 构建和部署

### 开发环境构建

#### Linux 构建
```bash
# 基本构建
chmod +x build_linux.sh
./build_linux.sh

# 仅构建GUI应用
./build_linux.sh --gui-only

# 构建单文件GUI（无符号链接）
./build_linux.sh --gui-onefile

# 仅构建CLI应用
./build_linux.sh --cli-only

# 修复已构建目录的符号链接问题
./build_linux.sh --fix-symlinks
```

**⚠️ 符号链接问题**：默认构建的 `dist` 目录可能包含符号链接，复制到 FAT32/exFAT 等文件系统时会失败。新版本构建脚本会自动处理此问题。更多信息请查看 [SYMLINK_FIX_GUIDE.md](SYMLINK_FIX_GUIDE.md)。

#### Windows 构建
```bash
powershell -ExecutionPolicy Bypass -File build_win.ps1
```

### 生产环境部署
1. 确保所有依赖已安装
2. 配置Ollama服务
3. 测试环境检查功能
4. 运行构建脚本生成可执行文件

## 🔍 故障排除

### 常见问题

#### 复制dist目录时出现 "Filesystem does not support symbolic links"
**问题**：在复制 `dist` 目录到 FAT32/exFAT 等文件系统时出错。

**解决方案**：
```bash
# 方法1：使用修复命令（推荐）
./build_linux.sh --fix-symlinks

# 方法2：重新构建
./build_linux.sh

# 方法3：使用 onefile 模式（完全避免符号链接）
./build_linux.sh --gui-onefile
```

详细说明请查看 [SYMLINK_FIX_GUIDE.md](SYMLINK_FIX_GUIDE.md)。

#### Ollama连接失败
```bash
# 检查服务状态
curl http://localhost:11480/api/tags

# 重启服务
ollama serve
```

#### OCR识别失败
```bash
# 检查Tesseract安装
tesseract --version

# 检查语言包
tesseract --list-langs
```

#### PST文件处理失败
```bash
# 检查libpst安装
python -c "import libpst; print('OK')"

# 或检查readpst工具
readpst --version
```

#### 内存不足
- 减少并行线程数: `--jobs 2`
- 分批处理大文件
- 增加系统内存

### 日志和调试
- 使用 `--verbose` 参数获取详细日志
- 检查 `文档摘要提示词.txt` 文件是否存在
- 查看Excel报表中的错误信息

## 🤝 贡献指南

1. Fork 项目
2. 创建功能分支
3. 提交更改
4. 推送到分支
5. 创建 Pull Request

## 📄 许可证

本项目采用 MIT 许可证 - 查看 [LICENSE](LICENSE) 文件了解详情

## 🙏 致谢

- [Ollama](https://ollama.ai/) - 本地AI服务
- [PyMuPDF](https://pymupdf.readthedocs.io/) - PDF处理
- [python-docx](https://python-docx.readthedocs.io/) - DOCX处理
- [python-pptx](https://python-pptx.readthedocs.io/) - PPTX处理
- [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) - OCR识别

## 📞 支持

如有问题或建议，请：
- 提交 [Issue](https://github.com/user/repo/issues)
- 发送邮件至: support@example.com
- 查看 [Wiki](https://github.com/user/repo/wiki) 获取更多文档

---

**版本**: 1.0.0  
**最后更新**: 2024年12月
