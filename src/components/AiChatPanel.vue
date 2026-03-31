<script setup lang="ts">
/**
 * AiChatPanel.vue — Simple AI chat for UnaXL.
 * User types a prompt → schema is fetched → Claude generates a query → data is written to Excel.
 */
import { ref, nextTick } from 'vue'
import { useAiOrchestrator } from '../composables/useAiOrchestrator'
import { supabase } from '../auth/supabase'

const emit = defineEmits<{
  (e: 'sendData', payload: string): void
}>()

const { state, isLoading, sendPrompt, reset } = useAiOrchestrator()
const inputText = ref('')
const chatContainer = ref<HTMLElement | null>(null)
  const table_data = ref<any>()

const convertToTableJson = (input: any): Record<string, any>[] => {
  const safeData = input?.results?.[0]?.data

  if (!safeData) {
    console.error('Invalid data format', input)
    return []
  }

  const periods = safeData.axes?.[0]?.[0]?.members || []
  const accounts = safeData.axes?.[1]?.[0]?.members || []
  const data = safeData.data || []

  const periodMap = new Map<number, string>()
  periods.forEach((p: any) => periodMap.set(p.key, p.caption))

  const accountMap = new Map<number, string>()
  accounts.forEach((a: any) => accountMap.set(a.key, a.caption))

  const resultMap = new Map<string, Record<string, any>>()

  accounts.forEach((acc: any) => {
    const row: Record<string, any> = { Account: acc.caption }

    periods.forEach((p: any) => {
      row[p.caption] = null
    })

    resultMap.set(acc.caption, row)
  })

  data.forEach((item: any) => {
    const colKey = item?.metadata?.[0]?.[0]
    const rowKey = item?.metadata?.[1]?.[0]

    const colName = periodMap.get(colKey)
    const rowName = accountMap.get(rowKey)

    if (!colName || !rowName) return

    const row = resultMap.get(rowName)
    if (!row) return

    row[colName] = item.data ?? null
  })

  return Array.from(resultMap.values())
}

const fetchData = async () => {
  const { data, error } = await supabase
    .from('response_data')
    .select('*')
    .order('created_at', { ascending: false })
    .limit(1)
    .single()

  if (error) console.error(error)
  else {
    console.log(data.data,"data.data")
    table_data.value = await convertToTableJson(data.data)
    console.log(table_data.value,"table_data.value")
  }
}

async function handleSend() {
  const text = inputText.value.trim()
  if (!text || isLoading.value) return
  inputText.value = ''
  await fetchData()
  await sendPrompt(text,table_data.value,emit)
  await nextTick()
  scrollToBottom()
}

function handleKeydown(e: KeyboardEvent) {
  if (e.key === 'Enter' && !e.shiftKey) {
    e.preventDefault()
    handleSend()
  }
}

function handleNewChat() {
  reset()
  inputText.value = ''
}

function scrollToBottom() {
  if (chatContainer.value) {
    chatContainer.value.scrollTop = chatContainer.value.scrollHeight
  }
}

function formatQueryJson(json: Record<string, unknown>): string {
  return JSON.stringify(json, null, 2)
}

function formatMarkdown(text: string): string {
  if (!text) return ''
  return text
    .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')  // bold
    .replace(/\*(.*?)\*/g, '<em>$1</em>')               // italic
    .replace(/^\s*[-•]\s+(.+)$/gm, '<li>$1</li>')      // bullets
    .replace(/(<li>.*<\/li>)/gs, '<ul>$1</ul>')         // wrap bullets in ul
    .replace(/<\/ul>\s*<ul>/g, '')                      // merge adjacent ul
    .replace(/\n/g, '<br>')                              // line breaks
}

function stripJsonBlock(content: string): string {
  return content.replace(/```json[\s\S]*?```/g, '').trim() || 'Query generated.'
}

const examplePrompts = [
  'Show me Revenue for Q4 2025',
  'Income Statement for last 6 months',
  'Balance Sheet Actuals vs Forecast',
  'OPEX breakdown by department',
]
</script>

<template>
  <div class="ai-panel">

    <!-- ── Messages Area ──────────────────────────────── -->
    <div ref="chatContainer" class="ai-chat-area">

      <!-- Empty State -->
      <div v-if="state.messages.length === 0 && state.phase === 'idle'" class="ai-empty">
        <div class="ai-empty-icon">
          <i class="pi pi-sparkles"></i>
        </div>
        <h3 class="ai-empty-title">UnaXL AI</h3>
        <p class="ai-empty-sub">
          Describe what you need — I'll build the query and write data to your spreadsheet.
        </p>
        <div class="ai-examples">
          <button
            v-for="(p, i) in examplePrompts"
            :key="i"
            class="ai-example-btn"
            @click="inputText = p"
          >
            <i class="pi pi-arrow-right ai-example-icon"></i>
            <span>{{ p }}</span>
          </button>
        </div>
      </div>

      <!-- Messages -->
      <template v-for="(msg, i) in state.messages" :key="i">
        <!-- User Message -->
        <div v-if="msg.role === 'user'" class="ai-msg ai-msg--user">
          <div class="ai-bubble ai-bubble--user">{{ msg.content }}</div>
        </div>

        <!-- Assistant Message -->
        <div v-else class="ai-msg ai-msg--assistant">
          <div class="ai-avatar"><i class="pi pi-sparkles"></i></div>
          <div class="ai-bubble ai-bubble--assistant">
            <!-- Text content (strip the JSON block, render explanation as HTML) -->
            <div class="ai-content" v-html="formatMarkdown(stripJsonBlock(msg.content))"></div>

            <!-- Query badge -->
            <div v-if="msg.queryJson" class="ai-query-badge" @click="(msg as any)._showJson = !(msg as any)._showJson">
              <i class="pi pi-database"></i>
              <span>ModelQuery: {{ (msg.queryJson as any)?.model || 'generated' }}</span>
              <i :class="(msg as any)._showJson ? 'pi pi-chevron-up' : 'pi pi-chevron-down'" class="ai-query-toggle"></i>
            </div>

            <!-- Expandable JSON -->
            <pre v-if="msg.queryJson && (msg as any)._showJson" class="ai-json-block"><code>{{ formatQueryJson(msg.queryJson) }}</code></pre>

            <!-- Excel write confirmation -->
            <div v-if="msg.excelCell" class="ai-excel-badge">
              <i class="pi pi-check-circle"></i>
              Data written to cell <strong>{{ msg.excelCell }}</strong>
            </div>
            <div v-else-if="msg.queryJson && !msg.excelCell" class="ai-excel-warn">
              <i class="pi pi-info-circle"></i>
              Select a cell in Excel and re-run to write data.
            </div>
          </div>
        </div>
      </template>

      <!-- Loading indicator -->
      <div v-if="isLoading" class="ai-msg ai-msg--assistant">
        <div class="ai-avatar"><i class="pi pi-sparkles"></i></div>
        <div class="ai-bubble ai-bubble--assistant">
          <div class="ai-loading">
            <div class="ai-dots">
              <span class="ai-dot"></span><span class="ai-dot"></span><span class="ai-dot"></span>
            </div>
            <span class="ai-loading-text">Analysing…</span>
          </div>
        </div>
      </div>
    </div>

    <!-- ── Input Area ─────────────────────────────────── -->
    <div class="ai-input-area">
      <button
        v-if="state.messages.length > 0"
        class="ai-new-btn"
        title="New conversation"
        @click="handleNewChat"
      >
        <i class="pi pi-plus"></i>
      </button>
      <div class="ai-input-wrap">
        <textarea
          v-model="inputText"
          class="ai-input"
          :placeholder="isLoading ? 'Working…' : 'Ask UnaXL AI anything…'"
          :disabled="isLoading"
          rows="1"
          @keydown="handleKeydown"
        ></textarea>
        <button
          class="ai-send-btn"
          :disabled="!inputText.trim() || isLoading"
          @click="handleSend"
        >
          <i v-if="isLoading" class="pi pi-spin pi-spinner"></i>
          <i v-else class="pi pi-send"></i>
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
/* ── Layout ───────────────────────────────────────────── */
.ai-panel {
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  background: #f8f9fb;
}
.ai-chat-area {
  flex: 1;
  overflow-y: auto;
  padding: 12px;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

/* ── Empty State ──────────────────────────────────────── */
.ai-empty {
  flex: 1;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  text-align: center;
  padding: 16px;
}
.ai-empty-icon {
  width: 56px; height: 56px; border-radius: 16px;
  background: linear-gradient(135deg, #eb6535 0%, #f0825a 100%);
  display: flex; align-items: center; justify-content: center;
  margin-bottom: 14px;
  box-shadow: 0 6px 20px rgba(235,101,53,.3);
}
.ai-empty-icon i { font-size: 24px; color: #fff; }
.ai-empty-title { font-size: 16px; font-weight: 700; color: #1c1c1c; margin: 0 0 5px; }
.ai-empty-sub { font-size: 12px; color: #8f9397; margin: 0 0 18px; line-height: 1.5; max-width: 260px; }

.ai-examples { display: flex; flex-direction: column; gap: 5px; width: 100%; max-width: 300px; }
.ai-example-btn {
  display: flex; align-items: center; gap: 8px; width: 100%;
  padding: 9px 12px;
  background: #fff; border: 1px solid #e6ecf3; border-radius: 9px;
  cursor: pointer; text-align: left; font-size: 12px; font-weight: 500; color: #393a3b;
  transition: all 0.15s ease;
}
.ai-example-btn:hover { border-color: #eb6535; background: #fff5f2; }
.ai-example-icon { font-size: 10px; color: #eb6535; flex-shrink: 0; }

/* ── Messages ─────────────────────────────────────────── */
.ai-msg { display: flex; gap: 8px; align-items: flex-start; }
.ai-msg--user { justify-content: flex-end; }
.ai-avatar {
  width: 28px; height: 28px; border-radius: 50%;
  background: linear-gradient(135deg, #eb6535, #f0825a); color: #fff;
  display: flex; align-items: center; justify-content: center;
  flex-shrink: 0; font-size: 12px;
}
.ai-bubble {
  max-width: 88%; padding: 10px 14px; border-radius: 14px;
  font-size: 13px; line-height: 1.5;
}
.ai-bubble--user {
  background: #eb6535; color: #fff; border-bottom-right-radius: 4px;
}
.ai-bubble--assistant {
  background: #fff; color: #1c1c1c;
  border: 1px solid #e6ecf3; border-bottom-left-radius: 4px;
  box-shadow: 0 1px 3px rgba(0,0,0,.04);
}
.ai-content { word-break: break-word; white-space: normal; line-height: 1.6; }
.ai-content :deep(strong) { font-weight: 700; color: #1c1c1c; }
.ai-content :deep(em) { font-style: italic; color: #565759; }
.ai-content :deep(ul) {
  margin: 6px 0; padding-left: 0; list-style: none;
  border-left: 3px solid #eb6535; padding-left: 12px;
}
.ai-content :deep(li) {
  font-size: 12px; line-height: 1.6; color: #393a3b;
  padding: 2px 0;
}
.ai-content :deep(br + br) { display: none; }

/* ── Query Badge ──────────────────────────────────────── */
.ai-query-badge {
  display: inline-flex; align-items: center; gap: 6px;
  margin-top: 8px; padding: 5px 10px;
  background: linear-gradient(135deg, #f0f7ff, #e8f0fe);
  border: 1px solid #b8d4f0; border-radius: 8px;
  font-size: 11px; font-weight: 600; color: #1e5bab;
  cursor: pointer; user-select: none;
}
.ai-query-badge i { font-size: 12px; }
.ai-query-toggle { font-size: 10px !important; margin-left: 4px; }

/* ── JSON Block ───────────────────────────────────────── */
.ai-json-block {
  margin-top: 6px; padding: 10px;
  background: #1e1e2e; color: #a6e3a1; border-radius: 8px;
  font-size: 10px; font-family: 'SF Mono','Fira Code',monospace;
  overflow-x: auto; white-space: pre; line-height: 1.4;
  max-height: 200px; overflow-y: auto;
}

/* ── Excel Badge ──────────────────────────────────────── */
.ai-excel-badge {
  display: inline-flex; align-items: center; gap: 5px;
  margin-top: 6px; padding: 5px 10px;
  background: linear-gradient(135deg, #f0fff4, #dcfce7);
  border: 1px solid #86efac; border-radius: 8px;
  font-size: 11px; font-weight: 600; color: #16a34a;
}
.ai-excel-badge i { font-size: 12px; }
.ai-excel-warn {
  display: inline-flex; align-items: center; gap: 5px;
  margin-top: 6px; padding: 5px 10px;
  background: #fffbeb; border: 1px solid #fde68a; border-radius: 8px;
  font-size: 11px; color: #92400e;
}
.ai-excel-warn i { font-size: 12px; }

/* ── Loading ──────────────────────────────────────────── */
.ai-loading { display: flex; align-items: center; gap: 10px; }
.ai-dots { display: flex; gap: 3px; }
.ai-dot {
  width: 6px; height: 6px; border-radius: 50%;
  background: #eb6535; animation: dotBounce 1.2s ease-in-out infinite;
}
.ai-dot:nth-child(2) { animation-delay: 0.15s; }
.ai-dot:nth-child(3) { animation-delay: 0.3s; }
@keyframes dotBounce {
  0%,60%,100% { transform: translateY(0); opacity: 0.4; }
  30% { transform: translateY(-5px); opacity: 1; }
}
.ai-loading-text { font-size: 12px; color: #8f9397; }

/* ── Input Area ───────────────────────────────────────── */
.ai-input-area {
  padding: 10px;
  border-top: 1px solid #e6ecf3;
  background: #fff;
  display: flex; align-items: flex-end; gap: 8px;
}
.ai-new-btn {
  width: 34px; height: 34px; border-radius: 50%;
  border: 1px solid #e6ecf3; background: #fff; color: #8f9397;
  font-size: 13px; cursor: pointer;
  display: flex; align-items: center; justify-content: center;
  transition: all 0.15s ease; flex-shrink: 0;
}
.ai-new-btn:hover { border-color: #eb6535; color: #eb6535; background: #fff5f2; }
.ai-input-wrap {
  flex: 1; display: flex; align-items: flex-end;
  background: #f3f5f7; border: 1.5px solid #e6ecf3; border-radius: 12px;
  padding: 4px 4px 4px 12px; transition: border-color 0.15s ease;
}
.ai-input-wrap:focus-within { border-color: #eb6535; box-shadow: 0 0 0 3px rgba(235,101,53,.1); }
.ai-input {
  flex: 1; border: none; background: transparent; outline: none;
  font-size: 13px; font-family: inherit; color: #1c1c1c;
  resize: none; min-height: 30px; max-height: 80px; padding: 5px 0; line-height: 1.4;
}
.ai-input::placeholder { color: #acb1b6; }
.ai-input:disabled { opacity: 0.5; }
.ai-send-btn {
  width: 30px; height: 30px; border-radius: 8px; border: none;
  background: #eb6535; color: #fff; font-size: 13px; cursor: pointer;
  display: flex; align-items: center; justify-content: center;
  transition: all 0.15s ease; flex-shrink: 0;
}
.ai-send-btn:hover:not(:disabled) { background: #d4571e; }
.ai-send-btn:disabled { opacity: 0.4; cursor: not-allowed; }
</style>
