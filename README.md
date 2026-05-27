# mcp-wps-pptx

🖥️ MCP Server — 通过 Windows COM 自动化**实时操控 WPS 演示程序**制作 PPT。

让 AI 直接打开 WPS、添加幻灯片、填文字、插入图片表格、调整背景、保存文件——就像有个人在操作 WPS 一样。

> ⚠️ **仅支持 Windows**（依赖 WPS COM 接口）。WPS Office 需提前安装。

## English Introduction

**mcp-wps-pptx** is an MCP (Model Context Protocol) server that drives **WPS Presentation** (Kingsoft Office) in real-time via Windows COM automation.

Your AI agent can:
- Launch WPS and create presentations
- Add slides with various layouts
- Insert titles, body text, bullet points
- Add images, tables, and shapes
- Change slide backgrounds
- Save and close

> ⚠️ **Windows only** — WPS Office must be installed. COM automation requires a running WPS instance.

---

## 前置条件 / Prerequisites

| 条件 | 说明 |
|------|------|
| **Windows** | Win10 / Win11 |
| **WPS Office** | [wps.cn](https://www.wps.cn/) 下载安装，确保包含"WPS 演示" |
| **Python** | 3.8+ |
| **MCP 客户端** | Reasonix / Claude Desktop / 任何支持 MCP 的工具 |

---

## 安装 / Installation

### 方式一：uv（推荐）

```bash
uv tool install mcp-wps-pptx
```

### 方式二：pip

```bash
pip install mcp-wps-pptx
```

### 方式三：源码安装

```bash
git clone https://github.com/Wyc-12138/mcp-wps-pptx.git
cd mcp-wps-pptx
pip install -e .
```

---

## 配置 MCP 客户端

### Reasonix

在 Reasonix 会话中输入：

```
add_mcp_server(name="wps", transport="stdio",
  command="mcp-wps-pptx")
```

或者直接用 `python` 启动（开发模式）：

```
add_mcp_server(name="wps", transport="stdio",
  command="python", args=["-m", "mcp_wps_pptx.server"])
```

### Claude Desktop

在 `claude_desktop_config.json` 中添加：

```json
{
  "mcpServers": {
    "wps": {
      "command": "mcp-wps-pptx"
    }
  }
}
```

---

## 工具列表 / Tools

共 **15** 个工具：

| # | 工具 | 功能 |
|---|------|------|
| 1 | `launch_wps` | 启动 WPS 演示程序（或连接已运行实例） |
| 2 | `create_presentation` | 新建空白演示文稿 |
| 3 | `list_slide_layouts` | 列出所有可用版式 |
| 4 | `add_slide` | 添加幻灯片（支持 title / text / two_column / blank 等 8 种版式） |
| 5 | `add_title` | 填入标题文字 |
| 6 | `add_body_text` | 填入正文文字 |
| 7 | `add_bullet_points` | 添加项目符号列表 |
| 8 | `add_image` | 插入本地图片 |
| 9 | `add_table` | 插入表格（支持 CSV 格式数据） |
| 10 | `add_shape` | 插入形状（矩形/椭圆/箭头/线条/三角形等） |
| 11 | `set_slide_background` | 设置背景颜色（支持名称或 #RRGGBB） |
| 12 | `save_presentation` | 保存为 .pptx 文件 |
| 13 | `get_slide_count` | 获取幻灯片总数和当前页码 |
| 14 | `goto_slide` | 跳转到指定页 |
| 15 | `close_presentation` | 关闭演示文稿 |

---

## 示例对话 / Example

### 示例 1：制作项目汇报

```
用户：帮我做一份项目周报的PPT，4页

AI：
1. launch_wps()
2. create_presentation()
3. add_slide(layout="title")
4. add_title("Q4 项目周报")
5. add_slide(layout="text")
6. add_title("本周进展")
7. add_bullet_points("完成用户模块开发\n修复3个线上bug\n启动性能优化专项")
8. add_slide(layout="text")
9. add_title("下周计划")
10. add_bullet_points("上线v2.1版本\n完成性能压测\n撰写技术文档")
11. add_slide(layout="blank")
12. add_title("问题与风险")
13. add_body_text("暂无阻塞性问题，资源配置正常。")
14. set_slide_background("#1A1A2E")
15. save_presentation("C:\\Users\\me\\Desktop\\周报.pptx")
```

### 示例 2：带图片和表格

```
用户：做一个产品介绍PPT，第一页标题，第二页功能表格，第三页放截图

AI：
1. create_presentation()
2. add_slide(layout="title")
3. add_title("DeepSeek Chat — 产品介绍")
4. add_slide(layout="table")
5. add_title("核心功能对比")
6. add_table(rows=4, cols=3,
     data="功能,免费版,Pro版\n上下文,128K,1M\n并发,3,50\n价格,免费,¥99/月")
7. add_slide(layout="blank")
8. add_title("界面预览")
9. add_image("C:\\screenshots\\main-ui.png", left=100, top=120)
10. save_presentation("产品介绍.pptx")
```

---

## 项目结构

```
mcp-wps-pptx/
├── pyproject.toml              # 包元信息 + 依赖
├── README.md                   # 本文件
├── LICENSE                     # MIT
├── .gitignore
└── src/
    └── mcp_wps_pptx/
        ├── __init__.py
        └── server.py           # MCP Server 主程序
```

---

## 技术细节 / Technical Notes

### WPS COM 接口

WPS Office 兼容 Microsoft Office COM 接口规范，ProgID 为 `KWPP.Application`（部分版本为 `WPP.Application`）。

关键对象层次：

```
Application
  └── Presentations
        └── Presentation
              └── Slides
                    └── Slide
                          └── Shapes
                                ├── TextBox (文本框)
                                ├── Picture (图片)
                                ├── Table (表格)
                                └── Shape (形状)
```

### 已知限制

- **仅 Windows** — COM 自动化是 Windows 专属技术，macOS / Linux 无法使用
- **WPS 需安装** — 未装 WPS 时会报友好提示
- **不支持动画** — 当前版本不操控动画时间线
- **不支持图表** — Chart 对象较复杂，后续版本考虑支持

---

## License

MIT — 自由使用、修改、分发。
