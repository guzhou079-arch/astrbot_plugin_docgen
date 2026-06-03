# astrbot_plugin_docgen

AstrBot 文档工具箱插件 —— 让你的 Bot 生成和识别 Word / Excel / PPT / PDF 文件。

## 功能

### 📝 生成文档
| 命令 | 说明 |
|------|------|
| `/文档 <描述>` | 生成 Word (.docx) |
| `/表格 <描述>` | 生成 Excel (.xlsx) |
| `/PPT <描述>` | 生成 PowerPoint (.pptx) |

### 📖 识别文件
| 命令 | 说明 |
|------|------|
| `/读文件` | 识别并分析发送的文件 |
| `/读文件 帮我总结` | 带指令分析文件 |
| `/文件帮助` | 查看帮助信息 |

支持格式：PDF / Excel (.xlsx) / CSV / Word (.docx)

## 安装

在 AstrBot 管理面板 → 插件 → 通过 GitHub 安装，输入：
https://github.com/guzhou079-arch/astrbot_plugin_docgen
或手动将本仓库克隆到 `AstrBot/data/plugins/` 目录下，重启 AstrBot。

## 依赖

插件会自动安装以下依赖：

- python-docx
- openpyxl
- python-pptx
- pdfplumber
- aiohttp

## 使用示例
/文档 写一份关于人工智能发展趋势的报告
/表格 2024年各季度销售数据统计表
/PPT 关于AI在教育领域应用的演示文稿
/读文件 帮我总结这份报告的要点
## 平台支持

QQ / 微信 / 任何 AstrBot 已接入的平台均可使用。

## 许可证

AGPL-3.0
