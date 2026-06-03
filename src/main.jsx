import React from 'react';
import ReactDOM from 'react-dom/client';
import { Analytics } from '@vercel/analytics/react';

import MediSort_AI from './MediSort_AI';

import './index.css';

ReactDOM.createRoot(document.getElementById('root')).render(
    <>
        <MediSort_AI />
        <Analytics />
    </>
);
