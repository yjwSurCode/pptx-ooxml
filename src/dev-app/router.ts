import { createRouter, createWebHistory } from 'vue-router';
import UrlViewer from './views/UrlViewer.vue';

const router = createRouter({
  history: createWebHistory(),
  routes: [
    {
      path: '/',
      redirect: '/url-viewer',
    },
    {
      path: '/url-viewer',
      name: 'url-viewer',
      component: UrlViewer,
    },
  ],
});

export default router;
