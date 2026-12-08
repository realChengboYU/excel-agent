"""Build the LangGraph agent.

The agent is a ReAct-style agent (`create_react_agent`) over a vLLM
OpenAI-compatible chat model, with the declared workbook tools. The workbook
snapshot the agent reasons about is supplied per-turn through
`config.configurable` (see `pre_model_hook`), so the frontend can pass the
current grid state without polluting the visible chat message.
"""
from __future__ import annotations

import json
import os

from langchain_core.messages import SystemMessage
from langchain_core.runnables import RunnableConfig
from langchain_openai import ChatOpenAI
from langgraph.prebuilt import create_react_agent

from .tools import tools  # noqa: I001  (relative import; keep package context)


def _table_context(config: dict) -> str:
    """Render the workbook snapshot (if any) from config for the system prompt."""
    # The frontend passes the snapshot through `runConfig.custom`, which the
    # LangGraph runtime maps to `config.configurable`.
    configurable = (config or {}).get("configurable") or {}
    table = configurable.get("table") or {}
    sheets = table.get("sheets")
    if not sheets:
        return "(no table snapshot provided)"
    try:
        # sheets = [{"name": str, "header": [...], "sample_rows": [[...]], "total_rows": int}]
        lines: list[str] = []
        for i, sheet in enumerate(sheets[:5]):
            name = sheet.get("name", f"Sheet{i + 1}")
            header = sheet.get("header") or []
            total = sheet.get("total_rows", 0)
            sample = (sheet.get("sample_rows") or [])[:5]
            lines.append(f'Sheet {i}: "{name}" ({total} rows)')
            lines.append(f"  header: {', '.join(str(h) for h in header)}")
            for row in sample:
                lines.append(f"  row: {row}")
        return "\n".join(lines)[:4000]
    except Exception:  # pragma: no cover - defensive
        return "(unreadable table snapshot)"


def pre_model_hook(state: dict, config: RunnableConfig) -> dict:
    """Give the model the workbook snapshot without polluting the visible chat.

    `create_react_agent` feeds the model from the `llm_input_messages` channel
    (when present) rather than the user-facing `messages`. So we put the
    snapshot into `llm_input_messages` only, and never into `messages` — the
    frontend renders `messages`, so the snapshot stays out of the conversation.
    """
    table = (_table_context(dict(config)) if config else "(no config)")
    snapshot = SystemMessage(content=f"当前工作簿快照：\n{table}")
    # Base messages: the current model input already prepared, else the thread.
    base = state.get("llm_input_messages") or state.get("messages") or []
    return {"llm_input_messages": list(base) + [snapshot]}


def build_agent():
    base_url = os.environ.get("LLM_BASE_URL", "http://172.168.100.146:4000/v1")
    api_key = os.environ.get("LLM_API_KEY", "sk-")
    model_name = os.environ.get("LLM_MODEL", "smbs/LLM-284B-MXFP4")

    model = ChatOpenAI(
        base_url=base_url,
        api_key=api_key,
        model=model_name,
        temperature=0,
    )

    system = (
        "你是一个操作 Excel 电子表格（workbook）的助手。当前工作簿的快照会随每轮对话注入到模型输入中。"
        "工作簿包含一个或多个工作表（sheet），你可以通过工具的 sheet 参数按索引（从 0 开始）或名称引用工作表。"
        "单元格用 A1 引用（如 A1、B2）表示，行号从 1 开始，列用字母表示。"
        "你有一组声明式工具，可以：读写单元格（edit_cell、set_range、set_formula）、清除区域（clear_cells）、"
        "新增/删除行或列（add_row、add_column、delete_row、delete_column）、设置格式（format_cells）、"
        "排序与筛选（sort_range、filter）、读取数据（get_sheet_data，只读不修改）、"
        "数值统计（summarize_sheet，返回各数值列的 count/min/max/sum/mean，只读不修改）、"
        "创建图表（create_chart，从两列数据生成 bar/line/pie 图表，只校验并返回确认）、"
        "管理工作表（create_sheet、activate_sheet、rename_sheet、duplicate_sheet、delete_sheet）。"
        "请先用自然语言简要说明你的操作，再调用工具。"
        "只有在确定需要修改表格时才调用写类工具；需要了解数据或做分析统计时优先用 get_sheet_data / summarize_sheet。"
    )

    return create_react_agent(model, tools, prompt=system, pre_model_hook=pre_model_hook)
