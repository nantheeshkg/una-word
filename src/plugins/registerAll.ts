/**
 * Shared plugin/component registration used by both the main task pane
 * and the query-editor dialog entry points.
 */
import type { App } from 'vue'
import { createPinia } from 'pinia'
import { createI18n } from 'vue-i18n'
import PrimeVue from 'primevue/config'
import ConfirmationService from 'primevue/confirmationservice'
import ToastService from 'primevue/toastservice'
import Tooltip from 'primevue/tooltip'

import Button from 'primevue/button'
import Dialog from 'primevue/dialog'
import Select from 'primevue/select'
import InputText from 'primevue/inputtext'
import InputGroup from 'primevue/inputgroup'
import InputGroupAddon from 'primevue/inputgroupaddon'
import Textarea from 'primevue/textarea'
import ToggleSwitch from 'primevue/toggleswitch'
import Message from 'primevue/message'
import IconField from 'primevue/iconfield'
import InputIcon from 'primevue/inputicon'
import MultiSelect from 'primevue/multiselect'
import ContextMenu from 'primevue/contextmenu'
import FloatLabel from 'primevue/floatlabel'
import RadioButton from 'primevue/radiobutton'
import Checkbox from 'primevue/checkbox'
import ConfirmDialog from 'primevue/confirmdialog'
import Toast from 'primevue/toast'
import ProgressSpinner from 'primevue/progressspinner'
import ColorPicker from 'primevue/colorpicker'
import Tree from 'primevue/tree'
import Tabs from 'primevue/tabs'
import TabList from 'primevue/tablist'
import Tab from 'primevue/tab'
import TabPanels from 'primevue/tabpanels'
import TabPanel from 'primevue/tabpanel'

import FormControl from '../components/common/FormControl.vue'
import LoadingScreen from '../components/loaders/LoadingScreen.vue'
import LoadingSpinner from '../components/loaders/LoadingSpinner.vue'
import LoadingButton from '../components/loaders/LoadingButton.vue'
import UnaLoader from '../components/loaders/UnaLoader.vue'
import DataExplorer from '../components/common/DataExplorer.vue'
import FormulaEditor from '../components/common/FormulaEditor.vue'
import ListItem from '../components/ListItem.vue'

import { getTheme } from '../theme/index'

import 'primeicons/primeicons.css'
import '@fortawesome/fontawesome-free/css/all.min.css'
import '../theme/styles.scss'

export const registerAll = (app: App): void => {
    app.use(createPinia())

    const i18n = createI18n({
        legacy: false,
        locale: 'en',
        fallbackLocale: 'en',
        messages: {
            en: {
                common: {
                    all: 'All',
                    cancel: 'Cancel',
                    confirmation: 'Confirmation',
                    continue: 'Continue',
                    time: 'Time',
                    'paste-failed': 'Paste Failed',
                    'invalid-clipboard-data': 'Invalid clipboard data',
                },
                components: {
                    'query-modals': {
                        model: 'Model',
                        'data-type': 'Data Type',
                        'check-lid': 'Check LID',
                        'use-dimension-roles': 'Use Dimension Roles',
                        'reset-model-query-confirm': 'Changing this will reset the current query configuration. Continue?',
                        union: 'Union',
                        intersect: 'Intersect',
                        exclude: 'Exclude',
                        range: 'Range',
                        filter: 'Filter',
                        'add-member': 'Add Member',
                    },
                },
            },
        },
    })
    app.use(i18n)

    const themeConfig = getTheme()
    app.use(PrimeVue, themeConfig)
    app.use(ConfirmationService)
    app.use(ToastService)

    app.directive('tooltip', Tooltip)

    app.component('Button', Button)
    app.component('Dialog', Dialog)
    app.component('Select', Select)
    app.component('InputText', InputText)
    app.component('InputGroup', InputGroup)
    app.component('InputGroupAddon', InputGroupAddon)
    app.component('Textarea', Textarea)
    app.component('ToggleSwitch', ToggleSwitch)
    app.component('Message', Message)
    app.component('IconField', IconField)
    app.component('InputIcon', InputIcon)
    app.component('MultiSelect', MultiSelect)
    app.component('ContextMenu', ContextMenu)
    app.component('FloatLabel', FloatLabel)
    app.component('RadioButton', RadioButton)
    app.component('Checkbox', Checkbox)
    app.component('ConfirmDialog', ConfirmDialog)
    app.component('Toast', Toast)
    app.component('ProgressSpinner', ProgressSpinner)
    app.component('ColorPicker', ColorPicker)
    app.component('Tree', Tree)
    app.component('Tabs', Tabs)
    app.component('TabList', TabList)
    app.component('Tab', Tab)
    app.component('TabPanels', TabPanels)
    app.component('TabPanel', TabPanel)

    app.component('FormControl', FormControl)
    app.component('LoadingScreen', LoadingScreen)
    app.component('LoadingSpinner', LoadingSpinner)
    app.component('LoadingButton', LoadingButton)
    app.component('UnaLoader', UnaLoader)
    app.component('DataExplorer', DataExplorer)
    app.component('FormulaEditor', FormulaEditor)
    app.component('ListItem', ListItem)
}
