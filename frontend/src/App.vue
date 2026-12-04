<script setup lang="ts">
import ChatPanel from "./components/ChatPanel.vue";
import DataGrid from "./components/DataGrid.vue";
</script>

<template>
  <div class="app-shell">
    <main class="app-main">
      <DataGrid />
    </main>
    <aside class="app-chat">
      <ChatPanel />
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
}
</style>
