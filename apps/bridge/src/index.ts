import { startMcpStdioServer } from './office-mcp.js';
import { startBridgeServer } from './server.js';

async function main(): Promise<void> {
  try {
    const running = await startBridgeServer();
    const proto = running.tlsEnabled ? 'https' : 'http';
    console.log(
      `[antigravity-office-bridge] listening on ${proto}://127.0.0.1:${running.port} (office-only=true, sandbox=${running.config.defaultSandbox})`,
    );

    const shutdown = async () => {
      console.log('[antigravity-office-bridge] shutting down...');
      await running.close();
      process.exit(0);
    };

    process.on('SIGINT', shutdown);
    process.on('SIGTERM', shutdown);
  } catch (err) {
    console.error(
      '[antigravity-office-bridge] startup failed:',
      err instanceof Error ? err.message : err,
    );
    process.exit(1);
  }
}

if (process.argv.includes('--mcp')) {
  startMcpStdioServer();
} else {
  void main();
}
