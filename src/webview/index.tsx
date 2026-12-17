import { createRoot } from 'react-dom/client';
import { App, type HostApi } from './App';
import './styles.css';

declare function acquireVsCodeApi(): HostApi;

const container = document.getElementById('root');
if (container !== null) {
  createRoot(container).render(<App host={acquireVsCodeApi()} />);
}
