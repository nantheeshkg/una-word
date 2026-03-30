import { RequestType, TimePerspective } from '@/apiclient/client'

export const REQUEST_TYPES = Object.keys(RequestType)
  .filter(key => !isNaN(Number(RequestType[key as keyof typeof RequestType])))
  .filter(key => key === 'Kpi' || key === 'Metrics' || key === 'Stats' || key === 'Cohort')
  .map(key => ({
    label: key === 'Kpi' ? 'Diagnostic' : key,
    value: RequestType[key as keyof typeof RequestType] as number,
  }))

export const TIME_PERSPECTIVES = Object.keys(TimePerspective)
  .filter(key => !isNaN(Number(TimePerspective[key as keyof typeof TimePerspective])))
  .map(key => ({
    label: key,
    value: key,
  }))

// Converts old TimePerspective enum to string for backward compatibility
export const getTimePerspectiveDisplayValue = (
  timePerspectiveString: string | undefined | null,
  timePerspective: TimePerspective | undefined | null,
): string | undefined => {
  if (timePerspectiveString) return timePerspectiveString

  if (timePerspective === TimePerspective.MTD) return 'MTD'
  if (timePerspective === TimePerspective.QTD) return 'QTD'
  if (timePerspective === TimePerspective.YTD) return 'YTD'

  return undefined
}

export const PROPERTIES = [
  {
    label: 'Key',
    value: 'key',
  },
  {
    label: 'Name',
    value: 'name',
  },
  {
    label: 'Tag',
    value: 'tag',
  },
]

export const RELATIONSHIPS = [
  {
    label: 'Self',
    value: 'Self',
  },
  {
    label: 'Children',
    value: 'Children',
  },
  {
    label: 'Self & Children',
    value: 'SelfAndChildren',
  },
  {
    label: 'Descendants',
    value: 'Descendants',
  },
  {
    label: 'Self & Descendants',
    value: 'SelfAndDescendants',
  },
  {
    label: 'Leaf Descendants',
    value: 'LeafDescendants',
  },
  {
    label: 'Parent',
    value: 'Parent',
  },
  {
    label: 'First Sibling',
    value: 'FirstSibling',
  },
  {
    label: 'Last Sibling',
    value: 'LastSibling',
  },
  {
    label: 'Previous Sibling',
    value: 'PrevSibling',
  },
  {
    label: 'Next Sibling',
    value: 'NextSibling',
  },
  {
    label: 'Set',
    value: 'Set',
  },
]
