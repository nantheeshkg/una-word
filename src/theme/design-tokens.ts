// Una Design Tokens — from client's design-tokens.ts
// Imports palette from palette.js and components from components.js

import { UNA_PALETTE } from './palette'
import { UNA_COMPONENTS } from './components'

// Re-export palette for use elsewhere
export { UNA_PALETTE, MULTICOLOR_PALETTE } from './palette'

export const UNA_DESIGN_TOKENS = Object.freeze({
    primitive: {
        borderRadius: {
            sm: '2px',
            md: '4px',
        },
    },
    semantic: {
        focusRing: {
            width: 0,
        },
        colorScheme: {
            light: {
                ...UNA_PALETTE,
                formField: {
                    icon: { color: '{primary.500}' },
                },
            },
            dark: {
                ...UNA_PALETTE,
            },
        },
        icon: {
            size: '16px',
            small: '1rem',
            medium: '16px',
            large: '18px',
        },
    },
    components: UNA_COMPONENTS,
})
