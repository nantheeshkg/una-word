import { UNA_PALETTE } from './src/theme/palette.ts'

/** @type {import('tailwindcss').Config} */
export default {
    content: [
        './index.html',
        './query_editor.html',
        './src/**/*.{vue,js,ts,jsx,tsx}',
    ],
    theme: {
        extend: {
            colors: {
                primary: UNA_PALETTE.primary,
                surface: UNA_PALETTE.surface,
                success: UNA_PALETTE.success,
                info: UNA_PALETTE.info,
                help: UNA_PALETTE.help,
                warning: UNA_PALETTE.warning,
                danger: UNA_PALETTE.danger,
            },
        },
    },
    plugins: [],
}
