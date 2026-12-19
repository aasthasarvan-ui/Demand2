import 'dotenv/config';
import express from 'express';
import type { Request, Response } from 'express';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import { GoogleGenAI } from '@google/genai';

const ROOT_DIR = path.dirname(fileURLToPath(import.meta.url));
const PORT = Number(process.env.PORT || 3000);
const IS_PROD = process.env.NODE_ENV === 'production';

const SINGLE_TRUCK_SCHEMA = {
  type: 'object',
  properties: {
    vehicleNo: {
      type: 'string',
      description: 'Truck / Vehicle registration number extracted from the slip/row (e.g. PB04AA1234, HR38X1446, or HOLD if unassigned), else empty string.',
    },
    route: {
      type: 'string',
      description: 'Route name or code if printed (e.g. R-04, LUDHIANA, MOGA), else empty string.',
    },
    slipDate: {
      type: 'string',
      description: 'Date written on slip/sheet in YYYY-MM-DD format if visible, else empty string.',
    },
    remarks: {
      type: 'string',
      description: 'Any freight/driver/special note printed or handwritten for this truck, else empty string.',
    },
    items: {
      type: 'array',
      description: 'Ordered list of dealer/agency/SKU dispatch lines for this truck.',
      items: {
        type: 'object',
        properties: {
          partyToken: {
            type: 'string',
            description: 'DR code, AG no, POS code, or Sales Order number (e.g. DR105, AG 81, 81, POS1717, 1200456789).',
          },
          partyName: {
            type: 'string',
            description: 'Dealer or agency name written on slip/sheet.',
          },
          skuHint: {
            type: 'string',
            description: 'Material code (e.g. FG500014, FG500025) or short product name (e.g. DP 50KG, BGF, MK 25, CF) for this line. Leave empty only if no SKU breakdown is shown.',
          },
          qty: {
            type: 'number',
            description: 'Bag / unit quantity to load (use the final corrected/circled/modified number if handwritten edits exist; use 0 if crossed out or marked 0/skip; use 0 if qty is omitted meaning full pending order).',
          },
          crossedOut: {
            type: 'boolean',
            description: 'True if the line or SKU is struck through, cancelled, or marked X / cut on the slip.',
          },
          note: {
            type: 'string',
            description: 'Any short note next to this line (e.g. corrected from 50 to 30, hold, priority).',
          },
        },
        required: ['partyToken', 'partyName', 'skuHint', 'qty', 'crossedOut', 'note'],
        additionalProperties: false,
      },
    },
    warnings: {
      type: 'array',
      items: { type: 'string' },
      description: 'Any illegible text, smudged digits, or ambiguous vehicle/party readings for this truck.',
    },
  },
  required: ['vehicleNo', 'route', 'slipDate', 'remarks', 'items', 'warnings'],
  additionalProperties: false,
};

const SLIP_EXTRACTION_SCHEMA = {
  type: 'object',
  properties: {
    mode: {
      type: 'string',
      enum: ['SINGLE_TRUCK', 'MULTI_TRUCK_SHEET'],
      description: 'SINGLE_TRUCK if the photo/document shows 1 truck slip; MULTI_TRUCK_SHEET if it shows 2 or more trucks (dispatch register, summary sheet, multi-page PDF).',
    },
    trucks: {
      type: 'array',
      description: 'Array of all trucks found in the image or PDF (1 item for single slip, up to 50+ for a register sheet / multi-page PDF), ordered top-to-bottom and page-by-page.',
      items: SINGLE_TRUCK_SCHEMA,
    },
    warnings: {
      type: 'array',
      items: { type: 'string' },
      description: 'Overall document warnings (cropped edges, blurry rows, uncertain page sections).',
    },
  },
  required: ['mode', 'trucks', 'warnings'],
  additionalProperties: false,
};

async function startServer() {
  const app = express();
  app.use(express.json({ limit: '25mb' }));

  app.get('/api/health', (_req: Request, res: Response) => {
    res.json({ ok: true, geminiConfigured: Boolean(process.env.GEMINI_API_KEY) });
  });

  app.post('/api/scan-hardcopy-demand', async (req: Request, res: Response) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        res.status(503).json({
          error: 'GEMINI_API_KEY is not configured on the server.',
        });
        return;
      }

      const body = (req.body || {}) as {
        imageBase64?: unknown;
        fileBase64?: unknown;
        mimeType?: unknown;
        extraContext?: unknown;
      };

      const rawBase64 =
        typeof body.fileBase64 === 'string' && body.fileBase64.trim()
          ? body.fileBase64.trim()
          : typeof body.imageBase64 === 'string'
          ? body.imageBase64.trim()
          : '';
      const rawMime = typeof body.mimeType === 'string' ? body.mimeType.trim().toLowerCase() : 'image/jpeg';
      const extraContext = typeof body.extraContext === 'string' ? body.extraContext.trim().slice(0, 2000) : '';

      if (!rawBase64) {
        res.status(400).json({ error: 'No image or PDF data provided.' });
        return;
      }

      const cleanedBase64 = rawBase64.replace(/^data:[^;]+;base64,/i, '');
      const allowedImageMimes = new Set([
        'image/png',
        'image/jpeg',
        'image/jpg',
        'image/webp',
        'image/heic',
        'image/heif',
      ]);
      const isPdf = rawMime === 'application/pdf';
      const safeMime = isPdf
        ? 'application/pdf'
        : allowedImageMimes.has(rawMime)
        ? rawMime === 'image/jpg'
          ? 'image/jpeg'
          : rawMime
        : 'image/jpeg';

      const ai = new GoogleGenAI({
        apiKey,
        httpOptions: {
          headers: { 'User-Agent': 'aistudio-build' },
        },
      });

      const promptLines = [
        'Extract ALL dispatch truck demands from this image or PDF document.',
        'It may be EITHER:',
        '  - A single-truck loading slip (return mode: "SINGLE_TRUCK", trucks length 1), OR',
        '  - A multi-truck dispatch register / printed summary sheet / handwritten diary page / multi-page PDF listing 2 to 50 trucks (return mode: "MULTI_TRUCK_SHEET" with one entry in trucks[] per truck!).',
        'Look carefully for every truck block or register row:',
        '1. Vehicle / Gaadi No (e.g. PB04AA1234, HR38X1446, RJ14GA1234, or 4-digit suffix; leave "" if blank).',
        '2. Route name/code and date if present.',
        '3. Every dealer / party & SKU line for that truck (preserve loading sequence top-to-bottom):',
        '   - DR Code (e.g. DR105, 10045), AG No (e.g. AG 81, 81), POS Code (e.g. POS1717), or Sales Order.',
        '   - Party / Dealer name.',
        '   - SKU code (FG500014, FG...) or product name/short code (e.g. DP 50, BGF, MK, Calf, ByPass). If a matrix table has SKUs as column headers and numbers inside cells, emit one item per non-empty SKU cell (and crossed-out/0 cells with crossedOut: true, qty: 0).',
        '   - If a party code is written without any SKU qty breakdown (e.g. "PB04AA1234 -> 81, 105, 108"), emit each party with skuHint: "" and qty: 0 (meaning full pending order for that party).',
        '   - Final modified quantity: if a printed qty is cut/crossed and a handwritten corrected qty is written beside/above it, extract ONLY the final modified qty!',
        '   - If an entire SKU or party row is struck out or marked X / cut, set crossedOut: true and qty: 0.',
      ];
      if (extraContext) {
        promptLines.push(`Operator hint / pending context: ${extraContext}`);
      }

      const mediaPart = isPdf
        ? ({ type: 'document', mime_type: 'application/pdf', data: cleanedBase64 } as const)
        : ({ type: 'image', mime_type: safeMime, data: cleanedBase64 } as const);

      const interaction = await ai.interactions.create({
        model: 'gemini-4-hydrogen',
        system_instruction:
          'You are an accurate factory dispatch data-entry assistant reading Indian cattle-feed / agro loading slips, multi-truck dispatch register pages, and multi-page PDF sheets (up to 50 trucks per document). Return strict JSON matching the schema. Extract every visible truck cleanly without skipping rows, and never invent codes or quantities not visible in the document.',
        input: [
          mediaPart,
          { type: 'text', text: promptLines.join('\n') },
        ],
        generation_config: {
          thinking_level: 'low',
        },
        response_format: {
          type: 'text',
          mime_type: 'application/json',
          schema: SLIP_EXTRACTION_SCHEMA,
        },
        store: false,
      });

      const rawOutputText = interaction.output_text?.trim() || '';
      if (!rawOutputText) {
        res.status(502).json({ error: 'Empty response from vision model.' });
        return;
      }

      const cleanedJson = rawOutputText
        .replace(/^```(?:json)?\s*/i, '')
        .replace(/\s*```$/i, '')
        .trim();

      const parsed = JSON.parse(cleanedJson) as {
        mode?: string;
        trucks?: unknown[];
        warnings?: string[];
        vehicleNo?: string;
        route?: string;
        slipDate?: string;
        remarks?: string;
        items?: unknown[];
      };

      const normalizedTrucks = Array.isArray(parsed.trucks)
        ? parsed.trucks
        : parsed.items
        ? [
            {
              vehicleNo: parsed.vehicleNo || '',
              route: parsed.route || '',
              slipDate: parsed.slipDate || '',
              remarks: parsed.remarks || '',
              items: parsed.items || [],
              warnings: parsed.warnings || [],
            },
          ]
        : [];

      const mode =
        normalizedTrucks.length > 1 || parsed.mode === 'MULTI_TRUCK_SHEET'
          ? 'MULTI_TRUCK_SHEET'
          : 'SINGLE_TRUCK';

      res.json({
        ok: true,
        data: {
          mode,
          trucks: normalizedTrucks,
          warnings: Array.isArray(parsed.warnings) ? parsed.warnings : [],
        },
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Failed to scan hard-copy slip.';
      res.status(500).json({ error: msg });
    }
  });

  if (!IS_PROD) {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(ROOT_DIR, 'dist');
    if (fs.existsSync(distDir)) {
      app.use(express.static(distDir));
      app.get('/{*splat}', (_req: Request, res: Response) => {
        res.sendFile(path.resolve(distDir, 'index.html'));
      });
    }
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`GaadiDispatch server listening on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
