// PrimeVue Theme Configuration — matches Una's exact setup
import { cloneDeep, get, keys, set } from 'lodash'
import Aura from '@primevue/themes/aura'
import { UNA_PASSTHROUGH_TOKENS } from './passthrough'
import { UNA_DESIGN_TOKENS } from './design-tokens'
import { definePreset } from '@primevue/themes'

const COLOR_MAP: Record<string, string> = {
    emerald: 'primary',
    slate: 'surface',
    zinc: 'surface',
    sky: 'info',
    green: 'success',
    orange: 'warning',
    purple: 'help',
    red: 'danger',
}

const COLOR_MAP_KEYS = keys(COLOR_MAP)

const getAura = (): unknown => {
    const aura = cloneDeep(Aura)
    for (const key of ['semantic', 'components']) {
        set(aura, key, replaceValues(get(aura, key)))
    }
    return aura
}

/// Replaces all {color.###} substrings with {severity.###}
const replaceValues = (theme: unknown): unknown => {
    const stringified = JSON.stringify(theme)
    const regex = new RegExp(`\\{(${COLOR_MAP_KEYS.join('|')})\\.(\\d+)\\}`, 'g')
    const replaced = stringified.replace(regex, (_: string, color: string, shade: string) => {
        return `{${COLOR_MAP[color]}.${shade}}`
    })
    const result = JSON.parse(replaced)
    return result
}

export const getTheme = () => {
    const aura = getAura()
    const unaPreset = definePreset(aura, UNA_DESIGN_TOKENS)
    return {
        ripple: false,
        pt: UNA_PASSTHROUGH_TOKENS,
        theme: {
            preset: unaPreset,
            options: {
                prefix: 'p',
                darkModeSelector: '.dark-not-implemented',
                cssLayer: {
                    order: 'tailwind-base, tailwind-components, primeui, tailwind-utilities',
                    name: 'primeui',
                },
            },
        },
    }
}
