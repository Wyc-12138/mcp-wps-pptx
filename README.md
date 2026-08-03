# mcp-wps-pptx

`mcp-wps-pptx` 是一个仅支持 Windows 的 MCP Server，通过 WPS 演示的 COM 自动化接口实时控制 WPS。MCP 客户端可以通过它打开 WPS、新建幻灯片、插入文字、图片、表格和形状、设置背景、切换页面，并保存 `.pptx` 文件。

## 环境要求

- Windows 10 或 Windows 11
- 已安装包含 WPS 演示的 WPS Office
- Python 3.8+
- Claude Desktop 或其他支持 stdio MCP Server 的客户端

由于依赖 Windows COM 自动化，本项目不支持 macOS 或 Linux。

## 快速开始

```bash
git clone https://github.com/Wyc-12138/mcp-wps-pptx.git
cd mcp-wps-pptx
pip install -e .
python -m mcp_wps_pptx.server
```

然后在 MCP 客户端中连接该命令，先调用 `launch_wps`，再调用 `create_presentation`。

## 安装

推荐从源码安装：

```bash
git clone https://github.com/Wyc-12138/mcp-wps-pptx.git
cd mcp-wps-pptx
pip install -e .
```

如果包已经发布到你的包索引，也可以用 `uv` 安装：

```bash
uv tool install mcp-wps-pptx
```

或用 `pip` 安装：

```bash
pip install mcp-wps-pptx
```

## MCP 客户端配置

Claude Desktop 示例：

```json
{
  "mcpServers": {
    "wps": {
      "command": "mcp-wps-pptx"
    }
  }
}
```

开发模式：

```json
{
  "mcpServers": {
    "wps": {
      "command": "python",
      "args": ["-m", "mcp_wps_pptx.server"]
    }
  }
}
```

## 工具列表

| 工具 | 功能 | 前置状态 |
| --- | --- | --- |
| `launch_wps` | 启动或连接 WPS 演示 | 已安装 WPS |
| `create_presentation` | 新建演示文稿 | WPS 已启动 |
| `list_slide_layouts` | 查看支持的幻灯片版式 | Server 已运行 |
| `add_slide` | 按指定版式添加幻灯片 | 存在活动演示文稿 |
| `add_title` | 插入或更新标题 | 存在活动幻灯片 |
| `add_body_text` | 插入正文 | 存在活动幻灯片 |
| `add_bullet_points` | 插入项目符号列表 | 存在活动幻灯片 |
| `add_image` | 插入本地图片 | 存在活动幻灯片和本地图片路径 |
| `add_table` | 插入表格 | 存在活动幻灯片 |
| `add_shape` | 插入基础形状 | 存在活动幻灯片 |
| `set_slide_background` | 设置幻灯片背景颜色 | 存在活动幻灯片 |
| `save_presentation` | 保存为 `.pptx` | 存在活动演示文稿 |
| `get_slide_count` | 获取页数和当前页 | 存在活动演示文稿 |
| `goto_slide` | 跳转到指定页 | 存在活动演示文稿 |
| `close_presentation` | 关闭当前演示文稿 | 存在活动演示文稿 |

## 示例流程

```text
launch_wps()
create_presentation()
add_slide(layout="title")
add_title("项目周报")
add_slide(layout="text")
add_title("本周进展")
add_bullet_points("完成 API 集成\n修复界面问题\n准备发布说明")
save_presentation("%USERPROFILE%\\Desktop\\weekly-report.pptx")
```

## 项目结构

```text
mcp-wps-pptx/
|-- pyproject.toml
|-- README.md
|-- LICENSE
`-- src/
    `-- mcp_wps_pptx/
        |-- __init__.py
        `-- server.py
```

## 开发

```bash
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e .
python -m mcp_wps_pptx.server
```

建议通过 MCP 客户端进行手动测试。

## 已知限制

- 仅支持 Windows
- 需要安装 WPS Office，并且本机 COM 自动化可用
- 当前不支持动画时间线和图表编辑
- 不同 WPS 版本的 COM 行为可能存在差异
- 本 Server 会自动化本地图形界面应用，并且可以创建或修改文件；只应连接到可信 MCP 客户端

## 许可证

MIT。
