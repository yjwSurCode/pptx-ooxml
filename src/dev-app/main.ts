import { createApp } from 'vue';
import App from './App.vue';
import router from './router';
import '../../test/pages/styles/common.css';

createApp(App).use(router).mount('#app');
