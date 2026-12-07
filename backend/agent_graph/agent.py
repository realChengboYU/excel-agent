"""Build the LangGraph agent.

The agent is a ReAct-style agent (`create_react_agent`) over a vLLM
OpenAI-compatible chat model, with the declared table tools. The table snapshot
the agent reasons about is supplied per-turn through `config.configurable`
(see `pre_model_hook`), so the frontend can pass the current grid state without
polluting the visible chat message.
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
    """Render the table snapshot (if any) from config for the system prompt."""
    # The frontend passes the snapshot through `runConfig.custom`, which the
    # LangGraph runtime maps to `config.configurable`.
    configurable = (config or {}).get("configurable") or {}
    table = configurable.get("table")
    if not table:
        return "(no table snapshot provided)"
    try:
        # table = {"columns": [...], "rows": [{...}], "total_rows": int}
        cols = table.get("columns")
        rows = table.get("rows")
        total = table.get("total_rows", 0)
        return json.dumps(
            {"columns": cols, "sample_rows": rows, "total_rows": total},
            ensure_ascii=False,
        )[:4000]
    except Exception:  # pragma: no cover - defensive
        return "(unreadable table snapshot)"


def pre_model_hook(state: dict, config: RunnableConfig) -> dict:
    """Give the model the table snapshot without polluting the visible chat.

    `create_react_agent` feeds the model from the `llm_input_messages` channel
    (when present) rather than the user-facing `messages`. So we put the
    snapshot into `llm_input_messages` only, and never into `messages` — the
    frontend renders `messages`, so the snapshot stays out of the conversation.
    """
    table = (_table_context(dict(config)) if config else "(no config)")
    snapshot = SystemMessage(content=f"当前表格快照：\n{table}")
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
        "你是一个操作数据表格的助手。当前表格的快照会随每轮对话注入到模型输入中。"
        "你可以调用工具来修改单元格、新增/删除行、排序或筛选。"
        "请先用自然语言简要说明你的操作，再调用工具。"
        "行用 row_id 标识（row_id 在快照里给出），列用列 key。"
        "只有当你确定需要修改表格时才调用工具。"
    )

    return create_react_agent(model, tools, prompt=system, pre_model_hook=pre_model_hook)
