// Una Component Design Tokens — from Una's official theme (components.ts)
// PrimeVue component-level design token overrides
// CSS overrides live in primevue.overrides.css (@layer primeui)

export const UNA_COMPONENTS = Object.freeze({
    menu: {
        submenu: {
            label: {
                color: '{surface.800}',
            },
        },
    },
    datatable: {
        headerCell: {
            background: '{surface.100}',
        },
    },
    button: {
        colorScheme: {
            light: {
                md: {
                    fontSize: '{icon.medium}',
                },
                lg: {
                    fontSize: '{icon.large}',
                },
                sm: {
                    fontSize: '{icon.small}',
                },
            },
        },
    },
    chip: {
        root: {
            borderRadius: '{form.field.border.radius}',
            paddingY: 'calc({form.field.paddingY} + 1px)',
        },
        removeIcon: {
            size: '{icon.large}',
        },
        colorScheme: {
            light: {
                removeIcon: {
                    color: '{primary.color}',
                },
            },
        },
    },
    progressspinner: {
        colorScheme: {
            light: {
                color: {
                    1: '{primary.color}',
                    2: '{primary.color}',
                    3: '{primary.color}',
                    4: '{primary.color}',
                },
            },
        },
    },
    floatlabel: {
        colorScheme: {
            light: {},
        },
    },
    tabs: {
        tabList: {
            border: {
                width: '0',
                color: 'transparent',
            },
        },
        tab: {
            border: {
                width: '0',
                color: 'transparent',
            },
        },
        active: {
            bar: {
                background: 'transparent',
            },
            border: {
                width: '0',
                color: 'transparent',
            },
        },
    },
})
