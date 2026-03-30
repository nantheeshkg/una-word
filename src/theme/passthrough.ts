// Una Passthrough Tokens — from Una's official theme (passthrough.ts)
// PrimeVue component-level DOM attribute/class overrides
// Use Tailwind classes wherever possible instead of inline styles

interface PassthroughProps {
    props: Record<string, unknown>
}

export const UNA_PASSTHROUGH_TOKENS = Object.freeze({
    progressspinner: {
        root: {
            class: 'z-[5000] absolute inset-0 m-auto',
        },
    },
    blockui: {
        root: ({ props }: PassthroughProps) => {
            return {
                class: 'h-full w-full',
                style: !props.fullScreen && `min-height: 100px;`,
            }
        },
    },
    tablist: {
        tabs: {
            class: 'gap-4',
        },
    },
    tab: {
        root: {
            class: 'rounded-t-[5px] pt-5 pb-2',
        },
    },
    chip: {
        root: { class: 'max-w-[150px]' },
        label: 'whitespace-nowrap overflow-hidden text-ellipsis flex-grow',
        removeIcon: 'flex-shrink-0',
    },
    button: {
        icon(options: PassthroughProps) {
            if (options.props.text) {
                return {
                    onmouseenter: () => { },
                }
            }
        },
    },
    panel: {
        root: 'border',
    },
})
