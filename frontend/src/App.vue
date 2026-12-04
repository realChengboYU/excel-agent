<script setup lang="ts">
import DataGrid from "./components/DataGrid.vue";
</script>

<template>
  <div class="app-shell">
    <main class="app-main">
      <DataGrid />
    </main>
    <aside class="app-chat">
      <p>AI 聊天面板（待接入）</p>
    </aside>
  </div>
</template>

<style scoped>
.app-main {
  flex: 1;
  min-width: 0;
  display: flex;
}
.app-chat {
  width: 380px;
  border-left: 1px solid rgba(127, 127, 127, 0.25);
  background: #1a1a1a;
  color: #eee;
}
</style>
