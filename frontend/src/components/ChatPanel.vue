<script setup lang="ts">
import { nextTick, ref } from "vue";

import { sendAgentMessage } from "../lib/agent";
import { applyActions } from "../store";

interface ChatMessage {
  id: string;
  role: "user" | "assistant";
  text: string;
}

const messages = ref<ChatMessage[]>([]);
const input = ref("");
const busy = ref(false);
const viewport = ref<HTMLElement | null>(null);

let seq = 0;
const nextId = () => `m${++seq}`;

async function scrollToBottom() {
  await nextTick();
  viewport.value?.scrollTo({ top: viewport.value.scrollHeight, behavior: "smooth" });
}

async function send() {
  const text = input.value.trim();
  if (!text || busy.value) return;
  input.value = "";
  messages.value.push({ id: nextId(), role: "user", text });
  busy.value = true;
  try {
    const res = await sendAgentMessage(text);
    const applied = res.actions.length;
    let reply = res.text || (applied > 0 ? "已完成。" : "我没有要修改的内容。");
    if (applied > 0) {
      reply += `\n（已应用 ${applied} 个操作到表格）`;
    }
    // Apply the agent's actions to the live table.
    const { skipped } = applyActions(res.actions);
    if (skipped > 0) reply += `\n（跳过 ${skipped} 个无法应用的操作）`;
    messages.value.push({ id: nextId(), role: "assistant", text: reply });
  } catch (err) {
    messages.value.push({
      id: nextId(),
      role: "assistant",
      text: `出错了：${String(err)}`,
    });
  } finally {
    busy.value = false;
    await scrollToBottom();
  }
}
</script>

<template>
  <div class="chat-panel">
    <header class="chat-header">AI 助手</header>
    <div ref="viewport" class="chat-messages">
      <div v-if="messages.length === 0" class="chat-empty">
        可以这样问我：<br />
        “把第 1 行 name 改成 Ada”<br />
        “按 age 降序排序”<br />
        “删除 id 为 2 的行”
      </div>
      <div
        v-for="m in messages"
        :key="m.id"
        class="chat-message"
        :class="m.role"
        :data-message-id="m.id"
      >
        <div class="chat-bubble">{{ m.text }}</div>
      </div>
      <div v-if="busy" class="chat-message assistant">
        <div class="chat-bubble chat-bubble-thinking">正在思考…</div>
      </div>
    </div>
    <div class="chat-composer">
      <textarea
        v-model="input"
        class="chat-input"
        placeholder="输入消息…"
        rows="1"
        @keydown.enter.exact.prevent="send"
      ></textarea>
      <button class="chat-send" :disabled="busy || !input.trim()" @click="send">
        发送
      </button>
    </div>
  </div>
</template>

<style scoped>
.chat-panel {
  display: flex;
  flex-direction: column;
  height: 100%;
  background: #1a1a1a;
  color: #eee;
}
.chat-header {
  padding: 12px 16px;
  border-bottom: 1px solid rgba(127, 127, 127, 0.25);
  font-weight: 600;
}
.chat-messages {
  flex: 1;
  overflow-y: auto;
  padding: 16px;
  display: flex;
  flex-direction: column;
  gap: 12px;
}
.chat-empty {
  color: #888;
  font-size: 13px;
  line-height: 1.6;
}
.chat-message {
  display: flex;
}
.chat-message.user {
  justify-content: flex-end;
}
.chat-bubble {
  max-width: 85%;
  padding: 8px 12px;
  border-radius: 12px;
  font-size: 14px;
  line-height: 1.5;
  white-space: pre-wrap;
  word-break: break-word;
}
.chat-message.assistant .chat-bubble {
  background: #2a2a2a;
  border: 1px solid rgba(127, 127, 127, 0.25);
}
.chat-message.user .chat-bubble {
  background: #3b6ea5;
  color: #fff;
}
.chat-bubble-thinking {
  color: #999;
  font-style: italic;
}
.chat-composer {
  display: flex;
  gap: 8px;
  padding: 12px 16px;
  border-top: 1px solid rgba(127, 127, 127, 0.25);
}
.chat-input {
  flex: 1;
  resize: none;
  padding: 8px 10px;
  border-radius: 8px;
  border: 1px solid rgba(127, 127, 127, 0.35);
  background: #222;
  color: #eee;
  font: inherit;
  max-height: 120px;
}
.chat-send {
  align-self: flex-end;
  padding: 8px 14px;
  border-radius: 8px;
  border: none;
  background: #3b6ea5;
  color: #fff;
  cursor: pointer;
}
.chat-send:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}
</style>
