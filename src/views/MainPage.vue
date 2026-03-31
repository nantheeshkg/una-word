<template>
  <header class="flex py-2 px-4 justify-between bg-surface-800 items-center relative">
    <!-- Left: Una Logo (Full wordmark with white text) -->
    <div class="flex items-center">
      <UnaLogo class="text-white w-28 h-auto cursor-pointer" @click="reloadPage" />
    </div>

    <!-- Right: Status badges + avatar -->
    <div class="flex gap-1 items-center">
      <span class="inline-flex items-center gap-[3px] px-2 py-0.5 rounded-xl text-[10px] font-semibold text-white bg-white/20" v-if="auth.currentTenant.value">
        <i class="pi pi-building text-[9px]" /> {{ auth.currentTenant.value }}
      </span>
      <span class="inline-flex items-center gap-[3px] px-2 py-0.5 rounded-xl text-[10px] font-semibold text-white bg-white/20" v-if="linkedCellCount > 0">
        <i class="pi pi-link text-[9px]" /> {{ linkedCellCount }}
      </span>
      <span class="inline-flex items-center gap-[3px] px-2 py-0.5 rounded-xl text-[10px] font-semibold text-white bg-white/20 italic" v-if="isGuest">
        <i class="pi pi-user text-[9px]" /> Guest
      </span>
      <div ref="triggerRef">
        <Button
          text
          rounded
          class="!p-0 !w-8 !h-8 group"
          @click="showUserMenu = !showUserMenu"
        >
          <div class="h-full w-full rounded-full text-white text-sm bg-primary-600 group-hover:bg-primary-500 flex items-center justify-center font-semibold transition-colors">
            {{ isGuest ? 'G' : (auth.getInitials() || '?') }}
          </div>
        </Button>
      </div>
    </div>

    <!-- User dropdown menu -->
    <transition name="dropdown">
      <!-- Removed @click=showUserMenu=false from wrapper — it was firing before switchTenant -->
      <div
        ref="userMenuRef"
        class="absolute top-full right-2 bg-white rounded-[10px] shadow-[0_8px_30px_rgba(0,0,0,0.15)] min-w-[220px] z-[100] py-1.5 text-surface-900"
        v-if="showUserMenu"
        @click.stop
      >
        <div class="px-3.5 py-2">
          <strong class="block text-[13px]">{{ isGuest ? 'Guest User' : (auth.userName.value || 'User') }}</strong>
          <span class="text-[11px] text-surface-500">{{ isGuest ? 'No account connected' : auth.userEmail.value }}</span>
        </div>
        <hr class="border-0 border-t border-surface-100 my-1" />

        <!-- ── Tenant Switcher (matches web app design) ─────── -->
        <div v-if="!isGuest && auth.state.tenants.length > 1" class="px-3 py-2">
          <!-- Labeled outlined box trigger -->
          <div
            class="tenant-select-box"
            :class="{ 'tenant-select-box--open': showTenantDropdown }"
            @click.stop="showTenantDropdown = !showTenantDropdown"
          >
            <span class="tenant-select-box__label">Select Tenant</span>
            <span class="tenant-select-box__value">{{ auth.currentTenant.value || 'Select…' }}</span>
            <i class="tenant-select-box__chevron pi" :class="showTenantDropdown ? 'pi-chevron-up' : 'pi-chevron-down'" />
          </div>

          <!-- Dropdown list -->
          <div v-if="showTenantDropdown" class="tenant-select-list">
            <button
              v-for="t in auth.state.tenants"
              :key="t.tenant"
              class="tenant-select-item"
              :class="{ 'tenant-select-item--active': t.tenant === auth.currentTenant.value }"
              :disabled="tenantSwitching"
              @click.stop="switchTenant(t.tenant)"
            >
              <span>{{ t.tenant }}</span>
              <i v-if="tenantSwitching && t.tenant !== auth.currentTenant.value" class="pi pi-spinner pi-spin text-[11px]" />
            </button>
          </div>
        </div>

        <hr v-if="!isGuest && auth.state.tenants.length > 1" class="border-0 border-t border-surface-100 my-1" />
        
        <Button
          label="Sign Out"
          icon="pi pi-sign-out"
          text
          severity="danger"
          size="small"
          class="w-full"
          @click="handleLogout"
        />
      </div>
    </transition>
  </header>
  <main class="flex-1 overflow-y-auto flex flex-col relative">
    <Tabs value="0" class="flex-1 flex flex-col pt-5" @update:value="onTabChange">
      <TabList class="px-4 pt-2">
        <Tab value="0" class="flex-1 justify-center">
          <span class="text-sm font-semibold">Data</span>
        </Tab>
        <Tab value="1" class="flex-1 justify-center">
          <span class="text-sm font-semibold">Mapping</span>
        </Tab>
        <Tab value="2" class="flex-1 justify-center">
          <span class="flex items-center gap-1.5 text-sm font-semibold">
            <i class="pi pi-sparkles text-[#eb6535]" style="font-size: 13px;"></i>
            UnaXL AI
          </span>
        </Tab>
      </TabList>

      <TabPanels class="flex-1">
        <!-- ── Data Tab ─────────────────────────── -->
        <TabPanel value="0" class="p-4 flex flex-col gap-4">
          <div class="flex gap-2">
            <Button
              label="Get Data"
              icon="pi pi-download"
              severity="secondary"
              :disabled="dataLoading"
              class="w-full justify-center addin-buttons"
              @click="() => getData()"
            />
          </div>
          <canvas ref="chartCanvas" style="display: none;"></canvas>
        </TabPanel>

        <!-- ── Mapping Tab ──────────────────────── -->
        <TabPanel value="1" class="p-4 flex flex-col gap-4">
          <div class="flex gap-2">
            <Button
              label="New Grid"
              icon="pi pi-plus"
              severity="secondary"
              outlined
              class="w-full justify-center addin-buttons"
              @click="newGrid"
            />
          </div>

          <!-- ── Grids on this Sheet ───────────────── -->
          <div class="flex flex-col gap-2">
            <div class="flex items-center justify-between">
              <span class="text-[11px] font-bold uppercase text-surface-400 tracking-wide">Created Grids</span>
              <Button
                icon="pi pi-refresh"
                text
                rounded
                size="small"
                class="!w-6 !h-6 !p-0"
                :disabled="gridListLoading"
                @click="loadSheetGrids"
              />
            </div>

            <div v-if="gridListLoading" class="text-xs text-surface-500 flex items-center gap-1 py-2 justify-center">
              <i class="pi pi-spin pi-spinner" /> Loading grids...
            </div>

            <div v-else-if="sheetGrids.length === 0" class="text-xs text-surface-400 italic py-2 text-center">
              No grids on this Doc
            </div>

            <div
              v-else
              v-for="grid in sheetGrids"
              :key="grid.name"
              class="flex items-center gap-2 bg-white border border-surface-200 rounded-lg px-3 py-2 cursor-pointer hover:bg-surface-50 transition-colors"
              @click="selectGrid(grid)"
            >
              <div class="flex-1 min-w-0">
                <div class="text-[13px] font-semibold text-surface-800 truncate">{{ gridModelName(grid) }}</div>
                <div class="text-[11px] text-surface-400 truncate" v-if="(grid.query as any)?.model || gridRangeDisplay(grid)">
                  <span v-if="(grid.query as any)?.model">{{ (grid.query as any).model }}</span>
                  <span v-if="(grid.query as any)?.model && gridRangeDisplay(grid)"> · </span>
                  <span v-if="gridRangeDisplay(grid)">{{ gridRangeDisplay(grid) }}</span>
                </div>
              </div>
              <Button
                icon="pi pi-pencil"
                text
                rounded
                size="small"
                severity="secondary"
                class="!w-7 !h-7 !p-0"
                @click="editGrid(grid)"
                v-tooltip.top="'Edit Grid'"
              />
              <Button
                icon="pi pi-trash"
                text
                rounded
                size="small"
                severity="danger"
                class="!w-7 !h-7 !p-0"
                @click="deleteGrid(grid)"
                v-tooltip.top="'Delete Grid'"
              />
            </div>
          </div>
        </TabPanel>

        <!-- ── UnaXL AI Tab ─────────────────────── -->
        <TabPanel value="2" class="flex flex-col" style="height: calc(100vh - 120px); padding: 0;">
          <AiChatPanel @sendData="insertReportSection" />
        </TabPanel>
      </TabPanels>
    </Tabs>

    <div v-if="dataLoading" class="fixed inset-0 bg-white/90 flex items-center justify-center z-[999]">
      <UnaLoader :message="dataLoadingMessage" />
    </div>
  </main>
</template>

<script setup lang="ts">
import { ref, watch, onMounted, onUnmounted, onBeforeUnmount } from 'vue'
import { usePivotStore } from '../composables/usePivotStore'
import { useExcelIntegration } from '../composables/useExcelIntegration'
import { useUnaApi } from '../composables/useUnaApi'
import { useExcelInit } from '../composables/useExcelInit'
import { useAuth } from '../auth/useAuth'
import IdentityProvider from '../auth/identityProviders'
import UnaLogo from '../components/UnaLogo.vue'
import { useRouter } from 'vue-router'
import AiChatPanel from '../components/AiChatPanel.vue'
import { ModelQuery } from '../apiclient/client'
import * as Api from '../services/api'

import type { ChartType } from 'chart.js';


const tenantSwitching = ref(false)

const userMenuRef = ref<HTMLElement | null>(null);
const triggerRef = ref<HTMLElement | null>(null);

const handleClickOutside = (event: MouseEvent) => {
  
  const target = event.target as Node;

  // ❗ ignore if clicking inside dropdown
  if (userMenuRef.value?.contains(target)) return;

  // ❗ ignore if clicking trigger button
  if (triggerRef.value?.contains(target)) return;

  // otherwise close
  showUserMenu.value = false;
};

onBeforeUnmount(() => {
  document.removeEventListener('mousedown', handleClickOutside);
});


declare const Office: any
declare const Excel: any

const router = useRouter()
const { state, linkedCellCount, toasts, showToast, resetForSheetChange } = usePivotStore()
const excel = useExcelIntegration()
const una = useUnaApi()
const { initializeExcel, checkWorksheetChange, loadSheetLinks } = useExcelInit()
const auth = useAuth()


const showUserMenu = ref(false)
const showTenantDropdown = ref(false)
const isGuest = ref(false)
const loginLoading = ref(false)
const dataLoading = ref(false)
const dataLoadingMessage = ref('')
const showCellMap = ref(false)
const sheetGrids = ref<{ name: string; displayName: string; query: Record<string, unknown>;}[]>([])
const gridListLoading = ref(false)
const editingGridName = ref<string | null>(null)
  const saved_query_id = ref<string | ''>('')

const pendingGridDisplayName = ref<string | null>(null)
const currentModelQuery = ref(new ModelQuery({
  requestType: 0,
  useDimensionRoles: false,
  checkLID: false,
  axes: [],
  filters: [],
}))


// ── Toast icon helper ─────────────────────────────────────
const toastIcon = (severity: string) => {
  const icons: Record<string, string> = {
    success: 'pi pi-check-circle',
    error: 'pi pi-times-circle',
    warn: 'pi pi-exclamation-triangle',
    info: 'pi pi-info-circle',
  }
  return icons[severity] || 'pi pi-info-circle'
}

import { supabase } from '../auth/supabase'

import Chart from 'chart.js/auto'

const chartCanvas = ref<HTMLCanvasElement | null>(null)

const chartBorderPlugin = {
  id: 'chartBorder',
  afterDraw(chart: any) {
    const { ctx, chartArea } = chart;

    ctx.save();
    ctx.strokeStyle = '#000';
    ctx.lineWidth = 3;

    ctx.strokeRect(
      chartArea.left,
      chartArea.top,
      chartArea.right - chartArea.left,
      chartArea.bottom - chartArea.top
    );

    ctx.restore();
  }
};

const transformToChartData = (apiData: any) => {
  const periods = apiData.axes[0][0].members;
  const accounts = apiData.axes[1][0].members;
  const rawData = apiData.data;

  const labels = periods.map((p: any) => p.caption);

  const datasets = accounts.map((acc: any) => {
    const data = periods.map((period: any) => {
      const found = rawData.find((d: any) => {
        return (
          d.metadata[0][0] === period.key &&
          d.metadata[1][0] === acc.key
        );
      });

      return found ? found.data : 0;
    });

    return {
      label: acc.caption,
      data,
      borderWidth: 3,
      pointRadius: 4
    };
  });

  return { labels, datasets };
};

const generateChartImage = async (types: ChartType,json_data: any): Promise<string> => {
  const canvas = chartCanvas.value
  if (!canvas) throw new Error('Canvas not found')

  // 🔥 Set high resolution
  const width = 1600
  const height = 1000

  canvas.width = width
  canvas.height = height

  const { labels, datasets } = transformToChartData(json_data);

  const ctx = canvas.getContext('2d')
  if (!ctx) throw new Error('Canvas context not found')

  const chart = new Chart(ctx, {
    type: types,
    data: {
      labels,
      datasets
    },
    plugins: [chartBorderPlugin],
    options: {
      responsive: false,
      animation: false,

      plugins: {
        legend: {
          labels: {
            color: '#000000',
            font: {
              size: 25, // bigger text
              weight: 'bold'
            }
          }
        },
        title: {
        display: true,
        text: 'My Chart',
        color: '#000000',
        font: {
          size: 30,
          weight: 'bold'
        }
      }
      },

      scales: {
        x: {
          ticks: {
            autoSkip: false,
            color: '#000000',
            font: {
              size: 25,
              weight: 'bold'
            }
          },
          grid: {
            lineWidth: 3
          }
        },
        y: {
          ticks: {
            autoSkip: false,
            color: '#000000',
            font: {
              size: 25,
              weight: 'bold'
            }
          },
          grid: {
            lineWidth: 3
          }
        }
      }
    }
  })

  // wait for render
  await new Promise((resolve) => setTimeout(resolve, 200))

  // 🔥 export high-quality image
  const base64 = canvas.toDataURL('image/png', 1.0)

  chart.destroy()

  return base64.split(',')[1]
}

const insertImageToWord = async (base64: string): Promise<void> => {
  if (!(window as any).Word) return

  await (window as any).Word.run(async (context: any) => {
    const range = context.document.getSelection()

    range.insertInlinePictureFromBase64(
      base64,
      (window as any).Word.InsertLocation.insert
    )

    await context.sync()
  })
}

const insertChartToWord = async (type: ChartType,json_data: any) => {
  try {
    const base64 = await generateChartImage(type,json_data)
    await insertImageToWord(base64)
  } catch (err) {
    console.error('Chart insert error:', err)
  }
}

const insertReportSection = async (paragraph_data: string): Promise<void> => {
  await fetchData()
  if (!paragraph_data || typeof paragraph_data !== "string") {
    console.error("Invalid paragraph_data:", paragraph_data);
    return;
  }

  await (window as any).Word.run(async (context: any) => {
    let range = context.document.getSelection();

    const paragraphs = paragraph_data.split(/\n\s*\n/);

    paragraphs.forEach((text: string) => {
      let cleanText = text.trim();
      if (!cleanText) return;

      const isHeading = /^\*\*(.*)\*\*$/.test(cleanText);

      if (isHeading) {
        cleanText = cleanText.replace(/^\*\*|\*\*$/g, "");

        const para = range.insertParagraph(
          cleanText,
          (window as any).Word.InsertLocation.after
        );

        // ✅ FORCE heading style
        para.font.bold = true;
        para.font.size = 16; // or 18
        para.font.color = "black";

        range = para;
      } else {
        const para = range.insertParagraph(
          cleanText,
          (window as any).Word.InsertLocation.after
        );

        // ✅ FORCE normal text style
        para.font.bold = false;
        para.font.size = 11; // normal body size
        para.font.color = "black";

        range = para;
      }
    });

    await context.sync();
  });
};

const saveData = async (grid_data: any) => {
  const { data, error } = await supabase
    .from('grid_data')
    .insert([
      {
        user_id: '1',
        data: grid_data
      }
    ])
    .select()
    .single()

  if (error) console.error(error)
  else {
    saved_query_id.value = data.id
    fetchUnaData(grid_data)
  }
}

const fetchUnaData = async (query: any) => {
  try {
    const result = await Api.runUnaQuery([query]) as any
    saveResponseData(saved_query_id.value,result)
  } catch (error: any) {
    console.error('API Error:', error)
  }
}

const transformToTableData = (apiData: any): string[][] => {
  const periods = apiData.axes[0][0].members;
  const accounts = apiData.axes[1][0].members;
  const rawData = apiData.data;

  // Header row
  const header = ['Account', ...periods.map((p: any) => p.caption)];

  const rows = accounts.map((acc: any) => {
    const row = [acc.caption];

    periods.forEach((period: any) => {
      const found = rawData.find((d: any) => {
        return (
          d.metadata[0][0] === period.key &&
          d.metadata[1][0] === acc.key
        );
      });

      row.push(found ? String(found.data) : '0');
    });

    return row;
  });

  return [header, ...rows];
};

const insertTable = async (json_data: any): Promise<void> => {
  if (!(window as any).Word) return;

  await (window as any).Word.run(async (context: any) => {
    const range = context.document.getSelection();

    const data = transformToTableData(json_data);

    const table = range.insertTable(
      data.length,
      data[0].length,
      Word.InsertLocation.insert,
      data
    );

    // ✅ Apply table style
    table.styleBuiltIn = "TableGrid";

    // ✅ Auto fit columns properly
    table.autoFitBehavior(Word.AutoFitBehavior.autoFitContent);

    // ✅ Reduce font size
    const tableRange = table.getRange();
    tableRange.font.size = 9;
    tableRange.font.color = "black";

    // ✅ Prevent weird wrapping (IMPORTANT)
    tableRange.paragraphFormat.wordWrap = false;

    // ✅ Header formatting
    const headerRow = table.rows.getFirst();
    headerRow.font.bold = true;
    headerRow.font.size = 10;

    // ✅ Align header center
    headerRow.getRange().paragraphFormat.alignment = "Centered";

    // ✅ Align numbers center/right
    for (let i = 1; i < data.length; i++) {
      for (let j = 1; j < data[0].length; j++) {
        const cell = table.getCell(i, j);
        cell.body.paragraphs.getFirst().paragraphFormat.alignment = "Right";
      }
    }

    // ✅ First column (Account names) left aligned
    for (let i = 0; i < data.length; i++) {
      const cell = table.getCell(i, 0);
      cell.body.paragraphs.getFirst().paragraphFormat.alignment = "Left";
    }

    await context.sync();
  });
};



const saveResponseData = async (id: string,response_data: any) => {
  const { data, error } = await supabase
    .from('response_data')
    .insert([
      {
        grid_id: id,
        data: response_data
      }
    ])
    .select()

  if (error) console.error(error)
  else console.log('success',data)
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
    await insertTable(data.data.results[0].data)
    await insertChartToWord('line',data.data.results[0].data)
    await insertChartToWord('bar',data.data.results[0].data)
  }
}

// export const updateData = async (id: string, newData: any) => {
//   const { data, error } = await supabase
//     .from('grid_data')
//     .update({
//       data: newData
//     })
//     .eq('id', id)

//   if (error) {
//     console.error('Update error:', error)
//     throw error
//   }

//   return data
// }

// import { chartTemplate } from '../composables/lineChartTemplate'
// import { useChartGenerator } from '../composables/generateLineChart'

// const { generateXML, insertChart } = useChartGenerator()

// const data = {
//   categories: ['Jan', 'Feb', 'Mar', 'Apr'],
//   series: [
//     { name: 'Sales', data: [10, 20, 30, 40] },
//     { name: 'Profit', data: [5, 15, 25, 35] },
//     { name: 'Revenue', data: [8, 18, 28, 38] }
//   ]
// }
// const GetData = async () => {
//   const xml = generateXML(chartTemplate, data)
//   await insertChart(xml)
// }

const handleLogout = async () => {
  showUserMenu.value = false
  showTenantDropdown.value = false
  await auth.logout()
}

  const makeBold = async (): Promise<void> => {
    if (!(window as any).Word) return;

    await (window as any).Word.run(async (context: any) => {
      const range = context.document.getSelection();
      range.font.bold = true;
      await context.sync();
    });
  };

  const removeBold = async (): Promise<void> => {
    if (!(window as any).Word) return;

    await (window as any).Word.run(async (context: any) => {
      const range = context.document.getSelection();
      range.font.bold = false;
      await context.sync();
    });
  };

  const reloadPage = async () => {
    window.location.reload();
  }

  const switchTenant = async (tenantName: string) => {
    if (tenantSwitching.value || tenantName === auth.currentTenant.value) return
    showTenantDropdown.value = false
    showUserMenu.value = false
    tenantSwitching.value = true
    try {
      auth.changeTenant(tenantName)
      await loadPostLoginData()
      showToast('success', '', `Switched to ${tenantName}`)
    } catch (e: unknown) {
      const err = e as Error
      console.error('[App] Tenant switch failed:', err)
      showToast('error', '', 'Failed to switch tenant: ' + err.message)
    } finally {
      tenantSwitching.value = false
    }
  }

  const exitGuest = () => {
    isGuest.value = false
  }

  // ── Create a brand-new grid (reset state first) ──────────────────────
  const newGrid = () => {
    editingGridName.value = null

    // Auto-generate a unique default name based on existing grids on this sheet
    const baseName = 'New Matrix'
    const existingNames = new Set(sheetGrids.value.map(g => g.displayName || g.name || ''))
    let uniqueName = baseName
    if (existingNames.has(uniqueName)) {
      let suffix = 2
      while (existingNames.has(`${baseName}${suffix}`)) {
        suffix++
      }
      uniqueName = `${baseName}${suffix}`
    }
    pendingGridDisplayName.value = uniqueName

    currentModelQuery.value = new ModelQuery({
      requestType: 0,
      useDimensionRoles: false,
      checkLID: false,
      axes: [],
      filters: [],
    })
    openGridEditor()
  }

  // ── Open Grid Editor Dialog (reuses query-editor route with mode=grid) ──
  const openGridEditor = async () => {
    // Ensure named filters are loaded before passing to dialog
    // await loadNamedFilters()

    const origin = window.location.origin

    const params = new URLSearchParams()
    params.set('mode', 'grid')
    if (auth.state.session?.xApiToken) {
      params.set('token', auth.state.session.xApiToken)
    }
    if (auth.state.session?.tenant) {
      params.set('tenant', auth.state.session.tenant)
    }
    if (auth.state.session?.accessToken) {
      params.set('accessToken', auth.state.session.accessToken)
    }
    // Pass the current model query so columns/rows/filters are pre-populated
    if (currentModelQuery.value?.model) {
      const queryJson = currentModelQuery.value.toJSON
        ? currentModelQuery.value.toJSON()
        : currentModelQuery.value
      // Restore custom grid config properties that toJSON() drops
      const mq = currentModelQuery.value as any
      if (mq.insertRows !== undefined) queryJson.insertRows = mq.insertRows
      if (mq.insertColumns !== undefined) queryJson.insertColumns = mq.insertColumns
      if (mq.deleteRows !== undefined) queryJson.deleteRows = mq.deleteRows
      if (mq.deleteColumns !== undefined) queryJson.deleteColumns = mq.deleteColumns
      if (mq.allowRetrieve !== undefined) queryJson.allowRetrieve = mq.allowRetrieve
      if (mq.allowSave !== undefined) queryJson.allowSave = mq.allowSave
      if (mq.fillMissingValues !== undefined) queryJson.fillMissingValues = mq.fillMissingValues

      params.set('query', encodeURIComponent(JSON.stringify(queryJson)))
    }
    // Pass the grid display name so the GridEditor shows it instead of "New Matrix"
    if (pendingGridDisplayName.value) {
      params.set('gridName', pendingGridDisplayName.value)
    } else if (editingGridName.value) {
      params.set('gridName', editingGridName.value)
    }

    // Pass named filters to the dialog via localStorage (cross-window, tenant-scoped key)
    const filterStorageKey = `pivotxl_namedFilters_${auth.state.session?.tenant || 'default'}`
    // try {
    //   localStorage.setItem(filterStorageKey, JSON.stringify(namedFilters.value))
    // } catch (e) {
    //   console.error('[App] Failed to write namedFilters to localStorage:', e)
    // }

    const dialogUrl = `${origin}/una/query-editor?${params.toString()}`

    if (typeof Office !== 'undefined' && Office.context && Office.context.ui) {
      Office.context.ui.displayDialogAsync(
        dialogUrl,
        { height: 95, width: 95, displayInIframe: true },
        (asyncResult: any) => {
          if (asyncResult.status === Office.AsyncResultStatus.Failed) {
            showToast('error', '', 'Failed to open grid editor')
            return
          }

          const dialog = asyncResult.value

          dialog.addEventHandler(Office.EventType.DialogMessageReceived, (args: any) => {
            try {
              const message = JSON.parse(args.message)

              if (message.type === 'query-save' && message.query) {
                // Query Editor OK clicked — update in-memory query, but don't persist yet
                currentModelQuery.value = ModelQuery.fromJS(message.query)
                const mq = currentModelQuery.value as any
                if (message.query.allowRetrieve !== undefined) mq.allowRetrieve = message.query.allowRetrieve
                if (message.query.allowSave !== undefined) mq.allowSave = message.query.allowSave
                showToast('success', '', 'Model query saved')
                // Do NOT call persistModelQueryToExcel here — it would clear editingGridName
                // Do NOT close the dialog — user stays in GridEditor
              } else if (message.type === 'grid-name-change') {
                // Track the latest display name from the dialog in real-time
                pendingGridDisplayName.value = message.gridName as string
              } else if (message.type === 'grid-editor-close' && message.query) {
                // GridEditor closed — persist with display name + fetch data + close
                try { dialog.close() } catch (_e) { /* ignore */ }
                currentModelQuery.value = ModelQuery.fromJS(message.query)
                const mq = currentModelQuery.value as any
                if (message.query.allowRetrieve !== undefined) mq.allowRetrieve = message.query.allowRetrieve
                if (message.query.allowSave !== undefined) mq.allowSave = message.query.allowSave
                const displayName = (message.gridName as string) || pendingGridDisplayName.value || ''
                const originalName = (message.originalGridName as string) || ''
                setTimeout(async () => {
                  pendingGridDisplayName.value = null
                  message.query.displayName = displayName
                  message.query.originalName = originalName
                  saveData(message.query)
                  // await persistModelQueryToExcel(message.query, displayName, originalName)
                }, 0)
              } else if (message.type === 'query-editor-cancel') {
                // Cancel — just close dialog
                pendingGridDisplayName.value = null
                try { dialog.close() } catch (_e) { /* ignore */ }
              }
            } catch (e) {
              console.error('[App] Failed to parse grid editor message:', e)
            }
          })

          dialog.addEventHandler(Office.EventType.DialogEventReceived, (_args: any) => {
            // Dialog closed via X button — just reset state, don't persist anything
            pendingGridDisplayName.value = null
            editingGridName.value = null
          })
        }
      )
    } else {
      const popup = window.open(dialogUrl, 'GridEditor', 'width=1200,height=800')
      if (popup) {
        window.addEventListener('message', async function handler(event) {
          try {
            const message = typeof event.data === 'string' ? JSON.parse(event.data) : event.data

            if (message.type === 'query-save' && message.query) {
              // Query Editor OK clicked — save query but keep popup open
              currentModelQuery.value = ModelQuery.fromJS(message.query)
              const mq = currentModelQuery.value as any
              if (message.query.allowRetrieve !== undefined) mq.allowRetrieve = message.query.allowRetrieve
              if (message.query.allowSave !== undefined) mq.allowSave = message.query.allowSave
              showToast('success', '', 'Model query saved')
              // try {
              //   const sheetInfo = await ExcelService.getActiveWorksheetInfo()
              //   const propName = `modelQuery_${sheetInfo.worksheetName}`
              //   await ExcelService.saveModelQueryAsNamedRange(propName, message.query)
              // } catch (excelErr) {
              //   console.error('[App] Failed to save model query to Excel:', excelErr)
              // }
              // Do NOT close popup — user stays in GridEditor
            } else if (message.type === 'grid-editor-close' && message.query) {
              // GridEditor closed — rename if needed, then save query, fetch data, close popup
              currentModelQuery.value = ModelQuery.fromJS(message.query)
              const mq = currentModelQuery.value as any
              if (message.query.allowRetrieve !== undefined) mq.allowRetrieve = message.query.allowRetrieve
              if (message.query.allowSave !== undefined) mq.allowSave = message.query.allowSave
              const displayName = (message.gridName as string) || ''
              const originalName = (message.originalGridName as string) || ''
              try {
                // await persistModelQueryToExcel(message.query, displayName, originalName)
              } catch (excelErr) {
                console.error('[App] Failed to save model query to Excel:', excelErr)
              }
              pendingGridDisplayName.value = null
              popup.close()
              window.removeEventListener('message', handler)
            } else if (message.type === 'query-editor-cancel') {
              // Cancel — just close popup
              popup.close()
              window.removeEventListener('message', handler)
            }
          } catch {
            // Ignore non-JSON messages
          }
        })
      }
    }
  }

  onMounted(async () => {
    if ((window as any).Office) {
      await (window as any).Office.onReady();
      console.log("Office ready");
    }
    document.addEventListener('mousedown', handleClickOutside);
  });
</script>


