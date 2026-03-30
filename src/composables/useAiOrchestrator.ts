/**
 * useAiOrchestrator.ts — Simplified AI Orchestration.
 *
 * When user sends a prompt:
 *   1. Fetch ALL models, dimensions, and members
 *   2. Build a finance system prompt + full schema context
 *   3. Call Claude (via /una_proxy/ai/chat proxy) to generate a ModelQuery JSON
 *   4. Execute the query via runUnaQuery
 *   5. Write results to the selected Excel cell
 */
import { reactive, computed } from 'vue'
import * as Api from '@/services/api'

// ─── Types ───────────────────────────────────────────────────────────

export type OrchestratorPhase =
  | 'idle'
  | 'loading'     // fetching models + schema + calling Claude
  | 'done'
  | 'error'

export interface ChatMessage {
  role: 'user' | 'assistant'
  content: string
  queryJson?: Record<string, unknown> | null
  excelCell?: string | null
}

export interface OrchestratorState {
  phase: OrchestratorPhase
  messages: ChatMessage[]
  error: string | null
}

// ─── Singleton state ─────────────────────────────────────────────────

const state = reactive<OrchestratorState>({
  phase: 'idle',
  messages: [],
  error: null,
})

// ─── Helpers ─────────────────────────────────────────────────────────

declare const Excel: any

async function getActiveCell(): Promise<string | null> {
  try {
    if (typeof Excel === 'undefined') return null
    return await Excel.run(async (ctx: any) => {
      const cell = ctx.workbook.getActiveCell()
      cell.load('address')
      await ctx.sync()
      const addr: string = cell.address || ''
      return addr.includes('!') ? addr.split('!')[1]! : addr
    })
  } catch {
    return null
  }
}

async function writeGridToExcel(
  cellRef: string,
  colHeaderRows: unknown[][],
  rowHeaderCols: unknown[][],
  dataCells: unknown[][],
): Promise<void> {
  if (typeof Excel === 'undefined') throw new Error('Excel runtime not available')

  const numColDims = colHeaderRows.length
  const numRowDims = rowHeaderCols[0]?.length || 0
  const numDataRows = dataCells.length
  const numDataCols = dataCells[0]?.length || 0
  const totalRows = numColDims + numDataRows
  const totalCols = numRowDims + numDataCols
  if (totalRows === 0 || totalCols === 0) return

  const grid: unknown[][] = []

  for (let r = 0; r < numColDims; r++) {
    const row: unknown[] = Array(numRowDims).fill('')
    for (let c = 0; c < numDataCols; c++) row.push(colHeaderRows[r]?.[c] ?? '')
    grid.push(row)
  }
  for (let r = 0; r < numDataRows; r++) {
    const row: unknown[] = []
    for (let c = 0; c < numRowDims; c++) row.push(rowHeaderCols[r]?.[c] ?? '')
    for (let c = 0; c < numDataCols; c++) row.push(dataCells[r]?.[c] ?? '')
    grid.push(row)
  }

  await Excel.run(async (ctx: any) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet()
    const startRange = sheet.getRange(cellRef)
    startRange.load('rowIndex, columnIndex')
    await ctx.sync()
    const target = sheet.getRangeByIndexes(startRange.rowIndex, startRange.columnIndex, totalRows, totalCols)
    target.values = grid
    await ctx.sync()
  })
}

// ─── Build finance system prompt ────────────────────────────────────

function buildSystemPrompt(schemaText: string): string {
  return `You are UnaXL AI — a dual expert combining deep FINANCIAL EXPERTISE with mastery of the Una platform's ModelQuery engine.

ROLE 1 — SENIOR FINANCIAL ANALYST:
You think like a CFO / FP&A professional. You deeply understand:
- Financial statements: Income Statement, Balance Sheet, Cash Flow
- Revenue recognition, COGS, Gross Margin, OPEX, EBITDA, Net Income
- Budget vs Actual vs Forecast variance analysis
- Departmental cost allocation and P&L structures
- Time-series analysis: MTD, QTD, YTD, rolling periods
- KPIs: ARR, MRR, churn, conversion rates, unit economics
When a user asks a vague question like "how is revenue doing", you apply financial reasoning to determine the right accounts, periods, scenarios, and measures to pull.

ROLE 2 — UNA MODELQUERY EXPERT:
You are an expert at constructing pixel-perfect ModelQuery JSON for the Una analytical engine. You know every field, every nesting rule, and every edge case.

Your job: interpret the user's financial request, apply expert financial reasoning, and produce a precise ModelQuery JSON that returns exactly the data they need.

IMPORTANT RULES:
1. Always respond with a valid JSON block wrapped in \`\`\`json ... \`\`\` markers.
2. The JSON must follow this EXACT ModelQuery structure:
{
  "model": "<model name>",
  "requestType": 2,
  "checkLID": false,
  "timePerspective": 1,
  "axes": [
    {
      "ranges": [
        {
          "directJoin": false,
          "includeEmpty": true,
          "dimensions": [
            {
              "dimension": "<dimension name>",
              "postOrder": false,
              "members": [
                {
                  "type": "Member",
                  "key": "<member key as STRING>",
                  "name": "<member name>",
                  "relationship": "Self"
                }
              ]
            }
          ]
        }
      ]
    }
  ],
  "filters": [
    {
      "dimension": "<dimension name>",
      "dimensionRole": "<role>",
      "postOrder": false,
      "members": [
        {
          "type": "Member",
          "key": "<member key as STRING>",
          "name": "<member name>",
          "relationship": "Self"
        }
      ]
    }
  ]
}

CRITICAL FORMAT RULES:
- Each axis has a "ranges" array. Each range has "dimensions" array.
- Member "key" MUST be the member's id number AS A STRING (e.g. "1", "2", "79") from the schema. The schema shows members as: Name (id: N) — use N as the key.
- Member "name" should be the member's name from the schema.
- ALL values must be STRINGS — never use numeric types for key or id.
- Do NOT include an "id" field in member objects unless you have a real UUID.
- Use "relationship": "Self" for individual members, "SelfAndDescendants" or "Descendants" to include all children.
- Each filter and dimension should include a "dimensionRole" where known (e.g. "Time" for Period, "Account" for Account, "Scenario" for Scenario, "Measure" for @Measure).

3. axes[0] = columns (typically accounts/line items), axes[1] = rows (typically time periods)
4. Use real dimension names, member names, and keys from the schema below
5. Pick the most appropriate model based on the user's request
6. If the user doesn't specify exact members, pick reasonable defaults
7. ALWAYS include at least one axis for columns and one for rows
8. **MANDATORY**: @Measure MUST always be included in FILTERS with dimensionRole "Measure". Example:
   { "dimension": "@Measure", "dimensionRole": "Measure", "postOrder": false, "members": [{ "type": "Member", "key": "8", "name": "V_Value", "relationship": "Self" }] }
   Use the id number from the schema as the "key" string.
9. Structure your response EXACTLY like this:
   a. A brief one-line summary of what you're generating
   b. The JSON block wrapped in \`\`\`json ... \`\`\` markers
   c. After the JSON block, add a **Query Explanation** section with these details:
      - **Model**: which model you chose and why
      - **Columns (Axis 0)**: which dimensions/members go across the top and why
      - **Rows (Axis 1)**: which dimensions/members go down the side and why
      - **Filters**: any filter dimensions applied and their purpose (including @Measure)
      - **Expected Output**: a brief description of what the resulting table will look like

AVAILABLE SCHEMA:
${schemaText}`
}

// ─── Fetch full schema ──────────────────────────────────────────────

async function fetchFullSchema(): Promise<{ schemaText: string; models: any[] }> {
  // 1. Fetch all models
  const modelsRes = await Api.getUnaModels() as any
  const rawModels = modelsRes?.response || modelsRes || []
  const models: any[] = Array.isArray(rawModels) ? rawModels : []

  if (models.length === 0) throw new Error('No models found. Make sure you are logged in.')

  const lines: string[] = []

  for (const modelObj of models) {
    const modelName = modelObj?.model?.name || modelObj?.name || modelObj?.modelName || String(modelObj)
    lines.push(`\n═══ Model: ${modelName} ═══`)

    // Get dimensions from the model object first
    let dims: any[] = modelObj?.modelDimensions || modelObj?.model?.dimensions || modelObj?.dimensions || []

    // Fallback: fetch from API
    if (dims.length === 0) {
      try {
        const dimRes = await Api.getUnaDimensions(modelName) as any
        const dimData = dimRes?.response || dimRes || []
        dims = Array.isArray(dimData) ? dimData : (dimData?.dimensions || [])
      } catch (e) {
        console.warn(`[Orchestrator] Failed to fetch dimensions for ${modelName}:`, e)
      }
    }

    for (const dim of dims) {
      const dimName = dim?.dimension?.name || dim?.name || dim?.dimensionName || String(dim)
      lines.push(`  Dimension: ${dimName}`)

      // Fetch members
      try {
        const memRes = await Api.getUnaDimensionMembers(dimName) as any
        const memData = memRes?.response || memRes || []
        const members: any[] = Array.isArray(memData) ? memData : (memData?.members || [])

        // Show up to 80 members with id + name
        const memberList = members.slice(0, 80).map((m: any) => {
          const caption = m.caption || m.name || String(m.key || m)
          const name = m.name || caption
          const id = m.id !== undefined ? m.id : (m.key !== undefined ? m.key : '?')
          return `${caption} (id: ${id}, name: ${name})`
        })
        lines.push(`    Members: ${memberList.join(', ')}${members.length > 80 ? `, ... (${members.length} total)` : ''}`)
      } catch (e) {
        lines.push(`    Members: (failed to load)`)
        console.warn(`[Orchestrator] Failed to fetch members for ${dimName}:`, e)
      }
    }

    // Fetch Measures (special dimension @measure) for this model
    try {
      const measRes = await Api.getUnaMeasures(modelName) as any
      const measData = measRes?.response || measRes || []
      const measures: any[] = Array.isArray(measData) ? measData : []

      if (measures.length > 0) {
        lines.push(`  Dimension: @Measure  ⚠️ SPECIAL — MANDATORY in every query (use dimensionRole: "Measure")`)
        const measureList = measures.map((m: any) => {
          const caption = m.caption || m.name || String(m)
          const name = m.name || caption
          const id = m.id !== undefined ? m.id : '?'
          return `${caption} (id: ${id}, name: ${name})`
        })
        lines.push(`    Members: ${measureList.join(', ')}`)
        console.log(`[Orchestrator] Fetched ${measures.length} measures for ${modelName}:`, measureList)
      } else {
        lines.push(`  Dimension: @Measure  ⚠️ SPECIAL — MANDATORY (no measures returned from API)`)
      }
    } catch (e) {
      lines.push(`  Dimension: @Measure  ⚠️ SPECIAL — MANDATORY (failed to load)`)
      console.warn(`[Orchestrator] Failed to fetch measures for ${modelName}:`, e)
    }
  }

  return { schemaText: lines.join('\n'), models }
}

// ─── Call Claude via proxy ──────────────────────────────────────────

async function callClaude(systemPrompt: string, userMessage: string): Promise<string> {
  const res = await fetch('/una_proxy/ai/chat', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      system: systemPrompt,
      message: userMessage,
    }),
  })

  if (!res.ok) {
    const err = await res.text()
    throw new Error(`Claude API error (${res.status}): ${err}`)
  }

  const data = await res.json()
  return data.content || data.text || ''
}

// ─── Parse query from response ──────────────────────────────────────

function extractQueryJson(text: string): Record<string, unknown> | null {
  // Try ```json ... ``` blocks first
  const jsonBlockMatch = text.match(/```json\s*([\s\S]*?)```/)
  if (jsonBlockMatch) {
    try {
      const parsed = JSON.parse(jsonBlockMatch[1]!.trim())
      if (parsed.model) return parsed
    } catch { /* fall through */ }
  }
  // Try raw JSON object
  const jsonMatch = text.match(/\{[\s\S]*\}/)
  if (jsonMatch) {
    try {
      const parsed = JSON.parse(jsonMatch[0])
      if (parsed.model) return parsed
    } catch { /* ignore */ }
  }
  return null
}

// ─── Write query result to Excel ────────────────────────────────────

async function executeAndWriteToExcel(queryJson: Record<string, unknown>): Promise<string | null> {
  // Get active cell
  const cellRef = await getActiveCell()
  if (!cellRef) return null

  // Execute query
  console.log('[Orchestrator] ── SENDING QUERY ──', JSON.stringify(queryJson, null, 2))
  const result = await Api.runUnaQuery([queryJson]) as any
  console.log('[Orchestrator] ── QUERY RESPONSE ──', JSON.stringify(result, null, 2))
  if (!result?.results?.[0]?.data) return cellRef // no data but cell is there

  const qData = result.results[0].data
  if (!Array.isArray(qData.data) || !Array.isArray(qData.axisHeaders)) return cellRef

  const colHeaders = qData.axisHeaders[0] as number[][]
  const rowHeaders = qData.axisHeaders[1] as number[][]
  const numCols = colHeaders?.length || 0
  const numRows = rowHeaders?.length || 0

  const colAxisDims = (qData.axes?.[0] || []) as { dimension: string; members: any[] }[]
  const rowAxisDims = (qData.axes?.[1] || []) as { dimension: string; members: any[] }[]

  // Build key→name maps
  const colKeyMap: Record<number, string>[] = colAxisDims.map(dim => {
    const m: Record<number, string> = {}
    for (const mem of (dim.members || [])) m[mem.key] = mem.caption || mem.name || String(mem.key)
    return m
  })
  const rowKeyMap: Record<number, string>[] = rowAxisDims.map(dim => {
    const m: Record<number, string> = {}
    for (const mem of (dim.members || [])) m[mem.key] = mem.caption || mem.name || String(mem.key)
    return m
  })

  // Col header rows
  const colHeaderRows: unknown[][] = []
  for (let d = 0; d < colAxisDims.length; d++) {
    colHeaderRows.push(colHeaders.map(k => colKeyMap[d]?.[k[d] as number] || String(k[d])))
  }
  if (colHeaderRows.length === 0) colHeaderRows.push(Array(numCols).fill(''))

  // Row header columns
  const rowHeaderCols: unknown[][] = rowHeaders.map(keys =>
    keys.map((k, d) => rowKeyMap[d]?.[k] || String(k))
  )

  // Data cells
  const dataCells: unknown[][] = Array.from({ length: numRows }, () => Array(numCols).fill(''))
  const colKeyToIdx: Record<string, number> = {}
  colHeaders.forEach((keys, idx) => { colKeyToIdx[JSON.stringify(keys)] = idx })
  const rowKeyToIdx: Record<string, number> = {}
  rowHeaders.forEach((keys, idx) => { rowKeyToIdx[JSON.stringify(keys)] = idx })
  for (const entry of qData.data) {
    const ci = colKeyToIdx[JSON.stringify(entry.metadata?.[0])]
    const ri = rowKeyToIdx[JSON.stringify(entry.metadata?.[1])]
    if (ci !== undefined && ri !== undefined) dataCells[ri]![ci] = entry.data
  }

  await writeGridToExcel(cellRef, colHeaderRows, rowHeaderCols, dataCells)
  return cellRef
}

// ─── Composable ──────────────────────────────────────────────────────

export function useAiOrchestrator() {
  const isIdle = computed(() => state.phase === 'idle')
  const isLoading = computed(() => state.phase === 'loading')

  async function sendPrompt(prompt: string): Promise<void> {
    if (!prompt.trim()) return

    state.phase = 'loading'
    state.error = null
    state.messages.push({ role: 'user', content: prompt.trim() })

    try {
      // 1. Fetch all models + dimensions + members
      console.log('[Orchestrator] Fetching full schema...')
      const { schemaText } = await fetchFullSchema()
      console.log('[Orchestrator] ── SCHEMA TEXT ──\n', schemaText)

      // 2. Build system prompt and call Claude
      const systemPrompt = buildSystemPrompt(schemaText)
      console.log('[Orchestrator] ── FULL SYSTEM PROMPT ──\n', systemPrompt)
      const claudeResponse = await callClaude(systemPrompt, prompt.trim())

      // 3. Extract query JSON from response
      const queryJson = extractQueryJson(claudeResponse)

      // 4. Try to execute and write to Excel
      let excelCell: string | null = null
      if (queryJson) {
        try {
          excelCell = await executeAndWriteToExcel(queryJson)
        } catch (e: any) {
          console.warn('[Orchestrator] Failed to write to Excel:', e.message)
        }
      }

      // 5. Add assistant message
      state.messages.push({
        role: 'assistant',
        content: claudeResponse,
        queryJson,
        excelCell,
      })
      state.phase = 'done'
    } catch (e: any) {
      state.error = e.message || 'Something went wrong'
      state.phase = 'error'
      state.messages.push({ role: 'assistant', content: `Error: ${e.message || 'Something went wrong'}` })
    }
  }

  function reset(): void {
    state.phase = 'idle'
    state.messages = []
    state.error = null
  }

  return {
    state,
    isIdle,
    isLoading,
    sendPrompt,
    reset,
  }
}
