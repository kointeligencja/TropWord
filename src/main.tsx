import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import { initLang } from './i18n';
import './index.css';

initLang();

createRoot(document.getElementById('root')!).render(<App />);
