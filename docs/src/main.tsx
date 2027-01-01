import { StrictMode } from 'react';
import { createRoot } from 'react-dom/client';
import '@mantine/core/styles.css';
import '@mantine/notifications/styles.css';
import '@mantine/code-highlight/styles.css';
import './docs.css';
import { Root } from './Root';
import { legacyTarget, slugFromPath } from './site';

// Old `#/page` links still land on their page.
const moved = legacyTarget(window.location.hash);
if (moved) window.history.replaceState(null, '', moved);

createRoot(document.getElementById('root')!).render(
    <StrictMode>
        <Root initialSlug={slugFromPath(window.location.pathname)} />
    </StrictMode>
);
