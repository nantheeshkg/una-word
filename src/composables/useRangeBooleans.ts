import { computed, watch, type Ref, type WritableComputedRef } from 'vue'
import { cloneDeep } from 'lodash'
import type { QueryAxisRange } from '@/apiclient/client'

/**
 * Composable that manages `directJoin` and `includeEmpty` boolean fields
 * on query axis ranges. These fields are not part of the original PivotXL
 * client code — they are added for the Excel replication layer.
 *
 * Responsibilities:
 * - Ensures boolean fields are always initialized (never null/undefined)
 * - Provides computed get/set for the current range's booleans
 * - Watches ranges and initializes missing boolean fields
 */
export const useRangeBooleans = (
    queryAxisRanges: Ref<QueryAxisRange[]>,
    rangeIndex: Ref<number>,
    setQueryAxisRanges: (value: QueryAxisRange[]) => void,
    isAxis: Ref<boolean | undefined>,
): {
    currentDirectJoin: WritableComputedRef<boolean>
    currentIncludeEmpty: WritableComputedRef<boolean>
    ensureRangeBooleans: (range: any) => void
} => {
    // Computed get/set for range-level booleans — avoids desync
    // between parent useField (ranges array) and child useField (individual path)
    const currentDirectJoin = computed({
        get: () => queryAxisRanges.value?.[rangeIndex.value]?.directJoin ?? false,
        set: (val) => {
            const ranges = cloneDeep(queryAxisRanges.value || []) as QueryAxisRange[]
            if (ranges[rangeIndex.value]) {
                ranges[rangeIndex.value].directJoin = val
                setQueryAxisRanges(ranges)
            }
        },
    })

    const currentIncludeEmpty = computed({
        get: () => queryAxisRanges.value?.[rangeIndex.value]?.includeEmpty ?? false,
        set: (val) => {
            const ranges = cloneDeep(queryAxisRanges.value || []) as QueryAxisRange[]
            if (ranges[rangeIndex.value]) {
                ranges[rangeIndex.value].includeEmpty = val
                setQueryAxisRanges(ranges)
            }
        },
    })

    /**
     * Ensures directJoin and includeEmpty are set on a range object.
     * Call this when creating/cloning ranges or when validating query ranges.
     */
    const ensureRangeBooleans = (range: any): void => {
        if (range.directJoin == null) range.directJoin = false
        if (range.includeEmpty == null) range.includeEmpty = false
    }

    // Watch ranges and initialize boolean fields that may be missing
    watch(queryAxisRanges, (newRanges) => {
        if (!isAxis.value) return

        let needsUpdate = false
        const updatedRanges = (newRanges || []).map((r) => {
            const clone = { ...r }
            if (clone.directJoin == null) { clone.directJoin = false; needsUpdate = true }
            if (clone.includeEmpty == null) { clone.includeEmpty = false; needsUpdate = true }
            return clone
        })
        if (needsUpdate) {
            setQueryAxisRanges(updatedRanges as QueryAxisRange[])
        }
    }, { immediate: true })

    return {
        currentDirectJoin,
        currentIncludeEmpty,
        ensureRangeBooleans,
    }
}
