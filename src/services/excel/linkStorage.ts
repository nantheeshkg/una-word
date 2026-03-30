/** Excel Link Storage (Custom Properties). */

export const saveLinkToExcel = async (sheetId: string, cellAddress: string, linkData: unknown): Promise<void> => {
    if (window.ExcelLinkStorage) {
        try {
            await window.ExcelLinkStorage.saveLinkDataToExcel(sheetId, cellAddress, linkData)
            console.log('[ExcelService] Link saved for:', cellAddress)
        } catch (e) {
            console.error('[ExcelService] Save link failed:', e)
        }
    } else {
        console.error('[ExcelService] ExcelLinkStorage not available — link NOT saved!')
    }
}

export const deleteLinkFromExcel = async (sheetId: string, cellAddress: string): Promise<void> => {
    if (window.ExcelLinkStorage) {
        try {
            await window.ExcelLinkStorage.deleteLinkDataFromExcel(sheetId, cellAddress)
            console.log('[ExcelService] Link deleted for:', cellAddress)
        } catch (e) {
            console.error('[ExcelService] Delete link failed:', e)
        }
    } else {
        console.error('[ExcelService] ExcelLinkStorage not available — link NOT deleted!')
    }
}

export const getLinkForCell = async (sheetId: string, cellAddress: string): Promise<unknown> => {
    if (window.ExcelLinkStorage) {
        try {
            const data = await window.ExcelLinkStorage.getLinkDataForCell(sheetId, cellAddress)
            console.log('[ExcelService] getLinkForCell:', cellAddress, data ? 'FOUND' : 'NOT FOUND')
            return data
        } catch (e) {
            console.error('[ExcelService] Get cell link failed:', e)
            return null
        }
    }
    console.error('[ExcelService] ExcelLinkStorage not available — cannot read link!')
    return null
}

export const getAllLinksForSheet = async (sheetId: string): Promise<Record<string, unknown>> => {
    if (window.ExcelLinkStorage) {
        try {
            return await window.ExcelLinkStorage.getAllLinkDataFromExcel(sheetId)
        } catch (e) {
            console.error('[ExcelService] Get all links failed:', e)
            return {}
        }
    }
    console.error('[ExcelService] ExcelLinkStorage not available!')
    return {}
}
