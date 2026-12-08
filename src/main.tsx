import React from 'react';
import ReactDOM from 'react-dom/client';
import App from './App';
import { Osd } from './components/Osd';
import './styles.css';

const isOsd = window.location.hash === '#osd';
if (isOsd) document.documentElement.classList.add('osd-mode');

ReactDOM.createRoot(document.getElementById('root') as HTMLElement).render(
  <React.StrictMode>{isOsd ? <Osd /> : <App />}</React.StrictMode>,
);
