import { createRouter, createMemoryHistory, type RouteRecordRaw } from 'vue-router'

// Import views
import Login from '../views/Login.vue'
import MainPage from '../views/MainPage.vue'

// Add type here 👇
const routes: RouteRecordRaw[] = [
  {
    path: '/',
    name: 'Login',
    component: Login
  },
  {
    path: '/mainpage',
    name: 'MainPage',
    component: MainPage
  }
]

const router = createRouter({
  history: createMemoryHistory(),
  routes
})

export default router