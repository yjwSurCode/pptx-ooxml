import { createRouter, createWebHistory } from 'vue-router';
import UrlViewer from './views/UrlViewer.vue';

const router = createRouter({
  history: createWebHistory(),
  routes: [
    {
      path: '/',
      redirect: '/pptx-viewer',
    },
    {
      path: '/pptx-viewer',
      name: 'pptx-viewer',
      component: UrlViewer,
    },
  ],
});

export default router;
