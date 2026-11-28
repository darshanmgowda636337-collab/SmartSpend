
require('dotenv').config();

const express = require('express');
const app = express();

// Middleware
app.use(express.json());

// Import health routes
const healthRoutes = require('./routes/healthRoutes');

// Welcome API
app.get('/', (req, res) => {
    res.status(200).json({
        success: true,
        message: 'Welcome to SmartSpend Backend!'
    });
});

// Direct health-check API (temporary diagnostic)
app.get('/api/health', (req, res) => {
    res.status(200).json({
        success: true,
        message: 'Health API is working!',
        status: 'OK'
    });
});

// Existing health router
app.use('/api/health', healthRoutes);

// Handle unknown routes
app.use((req, res) => {
    res.status(404).json({
        success: false,
        message: `Route not found: ${req.method} ${req.originalUrl}`
    });
});

// Start server
const PORT = process.env.PORT || 5000;

const server = app.listen(PORT, () => {
    console.log(`SmartSpend server running on port ${PORT}`);
});

server.on('error', (error) => {
    console.error('Server error:', error);
});