import http from 'http';

const server = http.createServer((req, res) => {
  const options = {
    hostname: '127.0.0.1',
    port: 3446,
    path: req.url,
    method: req.method,
    headers: { ...req.headers, host: 'localhost:3446' }
  };

  const proxyReq = http.request(options, (proxyRes) => {
    res.writeHead(proxyRes.statusCode, proxyRes.headers);
    proxyRes.pipe(res, { end: true });
  });

  proxyReq.on('error', (err) => {
    res.writeHead(502, { 'Content-Type': 'text/plain' });
    res.end('Bad Gateway: ' + err.message);
  });

  req.pipe(proxyReq, { end: true });
});

server.listen(5174, () => {
  console.log('Bridge proxy listening on all interfaces (:5174) -> forwarding to 3446');
});
