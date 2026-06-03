import React from 'react';
import ReactDOM from 'react-dom/client';
import { inject } from '@vercel/analytics';

import MediSort_AI from './MediSort_AI';

import './index.css';

inject();

ReactDOM.createRoot(document.getElementById('root')).render(
    <MediSort_AI />
);
