const express = require('express');
const { createProxyMiddleware } = require('http-proxy-middleware');

const router = express.Router();

// Controle PO backend configuration
// The backend server.py runs on port 3040 by default
// In production, update TARGET_PO_HOST and TARGET_PO_PORT as needed
const TARGET_PO_HOST = process.env.PO_TARGET_HOST || 'localhost';
const TARGET_PO_PORT = process.env.PO_TARGET_PORT || '3040';
const TARGET_PO_URL = `http://${TARGET_PO_HOST}:${TARGET_PO_PORT}`;

console.log(`[controle_po-proxy] Configuring proxy to target: ${TARGET_PO_URL}`);

router.use(
  createProxyMiddleware({
    target: TARGET_PO_URL,
    changeOrigin: true,
    // NÃO precisa de pathRewrite pois o Express já removeu /po
    // quando montou web.use('/po', controlePoProxyRouter)
    // req.url chega aqui como /api/pos (já sem /po)
    proxyTimeout: 90000,
    timeout: 90000,
    onError: (err, req, res) => {
      console.error('[controle_po-proxy] Proxy error:', err.message);
      res.status(502).json({
        error: 'Bad Gateway',
        message: err.message || 'Failed to connect to Controle PO service',
      });
    },
    logLevel: 'debug',
  })
);

// Health check endpoint for the proxy itself
router.get('/health', (req, res) => {
  res.json({ status: 'ok', target: TARGET_PO_URL, path: req.path });
});

module.exports = router;