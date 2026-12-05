import {createRoot} from 'react-dom/client';
import App from './App.tsx';
import './index.css';

(window as unknown as Record<string, unknown>).__VITE_REACT_MOUNTED__ = true;
const standaloneEl = document.getElementById('standalonePortalRoot');
if (standaloneEl) {
  standaloneEl.style.display = 'none';
}

createRoot(document.getElementById('root')!).render(<App />);
