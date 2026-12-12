import readline from 'node:readline';
import type { OfficeRpcMethod } from '@antigravity-office/shared';

interface McpToolDef {
  name: string;
  description: string;
  rpcMethod: OfficeRpcMethod;
  inputSchema: Record<string, unknown>;
}

const OFFICE_TOOLS: McpToolDef[] = [
  {
    name: 'word_read_document',
    description:
      'Baca teks seleksi atau seluruh isi & struktur dokumen Microsoft Word yang sedang terbuka.',
    rpcMethod: 'word.read_document',
    inputSchema: {
      type: 'object',
      properties: {
        scope: {
          type: 'string',
          enum: ['selection', 'full_document'],
          description: 'Cakupan baca dokumen Word.',
        },
      },
      required: ['scope'],
    },
  },
  {
    name: 'word_edit_document',
    description:
      'Ubah isi dokumen Microsoft Word (sisipkan, ganti seleksi, tulis ulang seluruh dokumen, atau mode Track Changes).',
    rpcMethod: 'word.apply_edit',
    inputSchema: {
      type: 'object',
      properties: {
        actionType: {
          type: 'string',
          enum: ['word_insert', 'word_replace_selection', 'word_replace_all', 'word_track_changes'],
        },
        content: { type: 'string', description: 'Teks baru atau dokumen hasil revisi.' },
        summary: { type: 'string', description: 'Ringkasan singkat perubahan.' },
      },
      required: ['actionType', 'content', 'summary'],
    },
  },
  {
    name: 'word_add_comment',
    description: 'Tambahkan komentar review pada teks aktif di Microsoft Word.',
    rpcMethod: 'word.add_comment',
    inputSchema: {
      type: 'object',
      properties: {
        commentText: { type: 'string' },
        summary: { type: 'string' },
      },
      required: ['commentText', 'summary'],
    },
  },
  {
    name: 'excel_read_workbook',
    description:
      'Baca range terpilih atau struktur multi-sheet beserta header & sampel data di Microsoft Excel.',
    rpcMethod: 'excel.read_workbook',
    inputSchema: {
      type: 'object',
      properties: {
        scope: { type: 'string', enum: ['selection', 'workbook'] },
        sheetName: { type: 'string' },
        rangeAddress: { type: 'string' },
      },
      required: ['scope'],
    },
  },
  {
    name: 'excel_write_batch',
    description:
      'Tulis nilai atau rumus Excel secara batch ke satu atau beberapa range/sheet.',
    rpcMethod: 'excel.write_batch',
    inputSchema: {
      type: 'object',
      properties: {
        writes: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              sheetName: { type: 'string' },
              rangeAddress: { type: 'string' },
              values: { type: 'array' },
              formulas: { type: 'array' },
            },
            required: ['rangeAddress'],
          },
        },
        summary: { type: 'string' },
      },
      required: ['writes', 'summary'],
    },
  },
  {
    name: 'excel_manage_sheet',
    description: 'Tambah, ubah nama, atau hapus worksheet pada workbook Excel.',
    rpcMethod: 'excel.manage_sheet',
    inputSchema: {
      type: 'object',
      properties: {
        operation: { type: 'string', enum: ['add', 'rename', 'delete'] },
        sheetName: { type: 'string' },
        newName: { type: 'string' },
        summary: { type: 'string' },
      },
      required: ['operation', 'sheetName', 'summary'],
    },
  },
  {
    name: 'ppt_read_deck',
    description: 'Baca struktur slide, teks, dan speaker notes dari presentasi Microsoft PowerPoint.',
    rpcMethod: 'ppt.read_deck',
    inputSchema: {
      type: 'object',
      properties: {
        scope: { type: 'string', enum: ['selection', 'deck'] },
      },
      required: ['scope'],
    },
  },
  {
    name: 'ppt_edit_slides',
    description:
      'Buat slide baru, edit konten slide, hapus slide, atau susun ulang seluruh deck PowerPoint.',
    rpcMethod: 'ppt.edit_slides',
    inputSchema: {
      type: 'object',
      properties: {
        actionType: {
          type: 'string',
          enum: ['ppt_create_slide', 'ppt_edit_slides', 'ppt_delete_slide', 'ppt_reorder_slides'],
        },
        slides: { type: 'array', items: { type: 'object' } },
        order: { type: 'array', items: { type: 'number' } },
        summary: { type: 'string' },
      },
      required: ['actionType', 'summary'],
    },
  },
  {
    name: 'ppt_update_notes',
    description: 'Perbarui speaker notes pada slide PowerPoint.',
    rpcMethod: 'ppt.update_notes',
    inputSchema: {
      type: 'object',
      properties: {
        slideIndex: { type: 'number' },
        notes: { type: 'string' },
        summary: { type: 'string' },
      },
      required: ['slideIndex', 'notes', 'summary'],
    },
  },
];

async function dispatchToBridge(
  method: OfficeRpcMethod,
  params: Record<string, unknown>,
): Promise<unknown> {
  const ipcUrl = process.env.ANTIGRAVITY_OFFICE_IPC_URL;
  const ipcToken = process.env.ANTIGRAVITY_OFFICE_IPC_TOKEN;
  const wsSessionKey = process.env.ANTIGRAVITY_OFFICE_WS_KEY;

  if (!ipcUrl || !ipcToken || !wsSessionKey) {
    throw new Error('Bridge IPC environment belum tersedia untuk sesi ini.');
  }

  const res = await fetch(`${ipcUrl}/ipc/office-rpc`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-ipc-token': ipcToken,
    },
    body: JSON.stringify({ wsSessionKey, method, params }),
  });

  const data = (await res.json()) as { ok: boolean; result?: unknown; error?: string };
  if (!res.ok || !data.ok) {
    throw new Error(data.error ?? `IPC error HTTP ${res.status}`);
  }
  return data.result ?? { status: 'ok' };
}

function sendJsonRpc(msg: Record<string, unknown>): void {
  process.stdout.write(`${JSON.stringify(msg)}\n`);
}

export function startMcpStdioServer(): void {
  const rl = readline.createInterface({
    input: process.stdin,
    crlfDelay: Infinity,
  });

  rl.on('line', async (line) => {
    const trimmed = line.trim();
    if (!trimmed) {
      return;
    }

    let msg: Record<string, unknown>;
    try {
      msg = JSON.parse(trimmed) as Record<string, unknown>;
    } catch {
      return;
    }

    const id = msg.id as number | string | undefined;
    const method = typeof msg.method === 'string' ? msg.method : '';
    const params = (msg.params ?? {}) as Record<string, unknown>;

    if (method === 'initialize' && id !== undefined) {
      sendJsonRpc({
        jsonrpc: '2.0',
        id,
        result: {
          protocolVersion: '2024-11-05',
          capabilities: { tools: {} },
          serverInfo: { name: 'antigravity-office-mcp', version: '1.0.0' },
        },
      });
      return;
    }

    if (method === 'notifications/initialized') {
      return;
    }

    if (method === 'tools/list' && id !== undefined) {
      sendJsonRpc({
        jsonrpc: '2.0',
        id,
        result: {
          tools: OFFICE_TOOLS.map((t) => ({
            name: t.name,
            description: t.description,
            inputSchema: t.inputSchema,
          })),
        },
      });
      return;
    }

    if (method === 'tools/call' && id !== undefined) {
      const toolName = String(params.name ?? '');
      const toolArgs = (params.arguments ?? {}) as Record<string, unknown>;
      const def = OFFICE_TOOLS.find((t) => t.name === toolName);
      if (!def) {
        sendJsonRpc({
          jsonrpc: '2.0',
          id,
          result: {
            isError: true,
            content: [{ type: 'text', text: `Tool tidak dikenal: ${toolName}` }],
          },
        });
        return;
      }

      try {
        const result = await dispatchToBridge(def.rpcMethod, toolArgs);
        sendJsonRpc({
          jsonrpc: '2.0',
          id,
          result: {
            content: [{ type: 'text', text: JSON.stringify(result, null, 2) }],
          },
        });
      } catch (err) {
        sendJsonRpc({
          jsonrpc: '2.0',
          id,
          result: {
            isError: true,
            content: [
              {
                type: 'text',
                text: err instanceof Error ? err.message : 'Gagal menjalankan Office tool.',
              },
            ],
          },
        });
      }
    }
  });
}

const entryArg = process.argv[1] ?? '';
if (/office-mcp\.(js|ts)$/i.test(entryArg)) {
  startMcpStdioServer();
}
