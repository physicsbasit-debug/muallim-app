import { render } from 'preact';
import { App } from './app.jsx';
import './styles.css';
render(<App />, document.getElementById('app'));
if ('serviceWorker' in navigator && location.protocol === 'https:' && !location.hostname.includes('claudeusercontent')) {
  navigator.serviceWorker.register('./sw.js').catch(() => {});
}
