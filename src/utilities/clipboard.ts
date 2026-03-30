export enum PasteableType {
  MemberSelectionPane = 'MemberSelectionPane',
}

export interface Pasteable {
  type: PasteableType | string
  text?: string
  payload?: unknown
  filterProperty?: string
  filterOp?: string
  filterValue?: string
}

const CLIPBOARD_KEY = '__una_clipboard__'

export const writeClipboard = (data: Pasteable): void => {
  try {
    sessionStorage.setItem(CLIPBOARD_KEY, JSON.stringify(data))
  } catch (e) {
    console.warn('[clipboard] Failed to write:', e)
  }
}

export const readClipboard = async (expectedType?: PasteableType | string): Promise<Pasteable | undefined> => {
  try {
    const raw = sessionStorage.getItem(CLIPBOARD_KEY)
    if (!raw) return undefined

    const parsed = JSON.parse(raw) as Pasteable
    if (expectedType && parsed.type !== expectedType) return undefined
    return parsed
  } catch (e) {
    console.warn('[clipboard] Failed to read:', e)
    return undefined
  }
}
