import { ref, type Ref } from 'vue'

export interface MenuType {
  show: (event: Event) => void
  hide: () => void
}

const activeMenu = ref<MenuType | undefined>()

export const useContextMenu = (menuRef: Ref<MenuType | undefined>) => {
  const show = (event: Event): void => {
    if (activeMenu.value && activeMenu.value !== menuRef.value) {
      activeMenu.value.hide()
    }
    activeMenu.value = menuRef.value
    menuRef.value?.show(event)
  }

  const hide = (): void => {
    menuRef.value?.hide()
    if (activeMenu.value === menuRef.value) {
      activeMenu.value = undefined
    }
  }

  return { show, hide }
}
