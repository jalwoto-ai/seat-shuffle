import http from 'node:http';

const port = process.argv[2] || '3001';
const req = http.request(
  {
    hostname: '127.0.0.1',
    port,
    path: '/',
    method: 'GET',
    timeout: 3000,
  },
  (res) => {
    console.log(`seat-shuffle server is UP on http://localhost:${port} (status: ${res.statusCode})`);
    process.exit(0);
  },
);

req.on('timeout', () => {
  console.error(`seat-shuffle server check timed out on port ${port}`);
  req.destroy();
  process.exit(1);
});

req.on('error', () => {
  console.error(`seat-shuffle server is DOWN on http://localhost:${port}`);
  process.exit(1);
});

req.end();
