import express from 'express';
import type { Request, Response } from 'express';
import path from 'path';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';
import { GoogleGenAI, Type } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const MODEL_NAME = 'gemini-4-hydrogen';
const FALLBACK_MODEL_NAME = 'gemini-3.1-flash-lite';

function getAiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is not configured in the server environment.');
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

const sheetNestingResponseSchema = {
  type: Type.OBJECT,
  properties: {
    layouts: {
      type: Type.ARRAY,
      description:
        'An array of sheet layouts. Create a new sheet only when a part cannot fit on any existing sheets.',
      items: {
        type: Type.OBJECT,
        properties: {
          placedParts: {
            type: Type.ARRAY,
            description: 'List of parts placed on this sheet.',
            items: {
              type: Type.OBJECT,
              properties: {
                originalId: { type: Type.NUMBER, description: 'The original ID of the part.' },
                x: { type: Type.NUMBER, description: 'The x-coordinate of the top-left corner.' },
                y: { type: Type.NUMBER, description: 'The y-coordinate of the top-left corner.' },
                rotated: {
                  type: Type.BOOLEAN,
                  description: 'True if the part is rotated by 90 degrees.',
                },
              },
              required: ['originalId', 'x', 'y', 'rotated'],
            },
          },
        },
        required: ['placedParts'],
      },
    },
    unplacedParts: {
      type: Type.ARRAY,
      description: 'List of parts that could not be placed on any sheet.',
      items: {
        type: Type.OBJECT,
        properties: {
          originalId: {
            type: Type.NUMBER,
            description: 'The original ID of the part that could not be placed.',
          },
          quantity: {
            type: Type.NUMBER,
            description: 'The quantity of this part that could not be placed.',
          },
        },
        required: ['originalId', 'quantity'],
      },
    },
  },
  required: ['layouts', 'unplacedParts'],
};

const linearNestingResponseSchema = {
  type: Type.OBJECT,
  properties: {
    layouts: {
      type: Type.ARRAY,
      description: 'An array of stock bar layouts. Each represents one bar cut.',
      items: {
        type: Type.OBJECT,
        properties: {
          cuts: {
            type: Type.ARRAY,
            description: 'List of part lengths cut from this stock bar.',
            items: { type: Type.NUMBER, description: 'The length of the cut part.' },
          },
        },
        required: ['cuts'],
      },
    },
    unplacedParts: {
      type: Type.ARRAY,
      description: 'List of part lengths that could not be cut.',
      items: {
        type: Type.OBJECT,
        properties: {
          length: { type: Type.NUMBER },
          quantity: { type: Type.NUMBER },
        },
        required: ['length', 'quantity'],
      },
    },
  },
  required: ['layouts', 'unplacedParts'],
};

function getErrorStatus(error: unknown): number {
  if (error && typeof error === 'object' && 'status' in error) {
    const status = Number((error as { status?: unknown }).status);
    if (status >= 400 && status < 600) return status;
  }
  const msg = error instanceof Error ? error.message : String(error);
  if (msg.includes('"code":429') || msg.includes('RESOURCE_EXHAUSTED')) return 429;
  if (msg.includes('"code":403') || msg.includes('PERMISSION_DENIED')) return 403;
  if (msg.includes('"code":503') || msg.includes('UNAVAILABLE')) return 503;
  if (msg.includes('"code":400') || msg.includes('INVALID_ARGUMENT')) return 400;
  return 502;
}

async function withTransientRetry<T>(fn: () => Promise<T>, maxRetries = 1): Promise<T> {
  let attempt = 0;
  while (true) {
    try {
      return await fn();
    } catch (error) {
      const status = getErrorStatus(error);
      if ((status === 503 || status === 500) && attempt < maxRetries) {
        attempt += 1;
        await new Promise((resolve) => setTimeout(resolve, 500 * attempt));
        continue;
      }
      throw error;
    }
  }
}

async function generateWithModelFallback(
  ai: GoogleGenAI,
  contents: string,
  config?: Record<string, unknown>
) {
  try {
    return await withTransientRetry(() =>
      ai.models.generateContent({
        model: MODEL_NAME,
        contents,
        ...(config ? { config } : {}),
      })
    );
  } catch (primaryError) {
    if (getErrorStatus(primaryError) === 503) {
      return await withTransientRetry(() =>
        ai.models.generateContent({
          model: FALLBACK_MODEL_NAME,
          contents,
          ...(config ? { config } : {}),
        })
      );
    }
    throw primaryError;
  }
}

function resolvePort(): number {
  const portArgIdx = process.argv.indexOf('--port');
  if (portArgIdx !== -1 && process.argv[portArgIdx + 1]) {
    const parsed = Number(process.argv[portArgIdx + 1]);
    if (!Number.isNaN(parsed) && parsed > 0) return parsed;
  }
  if (process.env.NODE_ENV !== 'production') {
    return Number(process.env.DEFAULT_APP_PORT) || 3000;
  }
  if (process.env.PORT && process.env.PORT !== process.env.NGINX_PORT) {
    const parsed = Number(process.env.PORT);
    if (!Number.isNaN(parsed) && parsed > 0) return parsed;
  }
  return Number(process.env.DEFAULT_APP_PORT) || 3000;
}

async function startServer() {
  const app = express();
  const PORT = resolvePort();

  app.use(express.json({ limit: '2mb' }));

  // --- Gemini API Routes ---

  app.post('/api/gemini/material-density', async (req: Request, res: Response) => {
    const materialGrade = typeof req.body?.materialGrade === 'string' ? req.body.materialGrade.trim() : '';
    if (!materialGrade || materialGrade.length > 100) {
      res.status(400).json({ error: 'Invalid materialGrade parameter.' });
      return;
    }

    const prompt = `What is the density of "${materialGrade}" in kilograms per cubic meter (kg/m^3)? Provide only the numerical value. For example, if the density is 7850 kg/m^3, respond with "7850". If you can't find the exact grade, provide the density for the closest standard equivalent.`;

    try {
      const ai = getAiClient();
      let response;
      try {
        response = await generateWithModelFallback(ai, prompt, {
          tools: [{ googleSearch: {} }],
        });
      } catch (searchError) {
        if (getErrorStatus(searchError) === 429) {
          response = await generateWithModelFallback(ai, prompt);
        } else {
          throw searchError;
        }
      }

      const text = (response.text ?? '').trim();
      const numberMatch = text.replace(/,/g, '').match(/\d+(?:\.\d+)?/);
      const density = numberMatch ? parseFloat(numberMatch[0]) : NaN;
      const sources = response.candidates?.[0]?.groundingMetadata?.groundingChunks;

      if (!Number.isNaN(density) && density > 0) {
        res.json({ density, sources });
        return;
      }

      res.json({ density: null, sources });
    } catch (error: unknown) {
      const status = getErrorStatus(error);
      const message = error instanceof Error ? error.message : 'Failed to fetch material density.';
      console.error(`Error fetching material density for ${materialGrade}:`, error);
      res.status(status).json({ error: message });
    }
  });

  app.post('/api/gemini/sheet-nesting', async (req: Request, res: Response) => {
    const { sheetDef, partsForPrompt, partToPartDist, partToSheetDist, rotation } = req.body ?? {};
    if (!sheetDef || !Array.isArray(partsForPrompt)) {
      res.status(400).json({ error: 'Invalid sheet nesting payload.' });
      return;
    }

    const prompt = `You are an expert in 2D nesting optimization. Your task is to efficiently place a list of rectangular parts onto identical rectangular sheets to minimize the number of sheets used and the total waste area.

**Constraints:**
1.  **Sheet Boundaries:** All parts must be placed entirely within the sheet dimensions: length=${sheetDef.length}, width=${sheetDef.width}. Coordinates are from the top-left corner (0,0).
2.  **Edge Clearance:** A minimum distance of ${partToSheetDist} must be maintained between any part and the edge of the sheet.
3.  **Part Clearance:** A minimum distance of ${partToPartDist} must be maintained between any two parts.
4.  **No Overlap:** Parts cannot overlap.
5.  **Rotation:** Parts ${rotation === 'None' ? 'cannot be rotated.' : 'can be rotated by 90 degrees.'}

**Objectives:**
1.  **Primary Goal:** Place as many of the given parts as possible onto identical sheets of the specified size. Use the minimum number of sheets. Start by filling the first sheet completely before using a new one. Prioritize placing larger parts first.
2.  **Secondary Goal:** When multiple placement options have similar material utilization, prefer layouts that align parts horizontally. This creates larger, more usable rectangular offcuts and reduces scrap. For example, if a part can be placed vertically or horizontally with little difference in overall waste, choose the horizontal orientation.

**Input Parts:**
${JSON.stringify(partsForPrompt)}

**Output Format:**
You must provide your response in a JSON object that strictly adheres to the provided schema. The 'unplacedParts' list should only contain parts from the input list that you could not place.`;

    try {
      const ai = getAiClient();
      const response = await generateWithModelFallback(ai, prompt, {
        responseMimeType: 'application/json',
        responseSchema: sheetNestingResponseSchema,
      });

      const parsed = JSON.parse((response.text ?? '{}').trim());
      res.json(parsed);
    } catch (error: unknown) {
      const status = getErrorStatus(error);
      const message = error instanceof Error ? error.message : 'Failed to run AI sheet nesting.';
      console.error('AI Sheet Nesting Error:', error);
      res.status(status).json({ error: message });
    }
  });

  app.post('/api/gemini/linear-nesting', async (req: Request, res: Response) => {
    const { stockLength, partsForPrompt } = req.body ?? {};
    if (typeof stockLength !== 'number' || !Array.isArray(partsForPrompt)) {
      res.status(400).json({ error: 'Invalid linear nesting payload.' });
      return;
    }

    const prompt = `You are an expert in 1D cutting stock optimization. Your goal is to cut a list of required part lengths from standard stock bars to minimize waste.

**Stock Length:** ${stockLength}
**Parts List (length, quantity, length+allowance):**
${JSON.stringify(partsForPrompt)}

**Objective:**
Cut all the required parts using the minimum number of stock bars. For each bar, list the effective lengths of the parts you cut from it.

**Output Format:**
You must provide your response in a JSON object that strictly adheres to the provided schema. The output should contain a list of layouts (one for each stock bar used) and a list of any parts that could not be placed.
`;

    try {
      const ai = getAiClient();
      const response = await generateWithModelFallback(ai, prompt, {
        responseMimeType: 'application/json',
        responseSchema: linearNestingResponseSchema,
      });

      const parsed = JSON.parse((response.text ?? '{}').trim());
      res.json(parsed);
    } catch (error: unknown) {
      const status = getErrorStatus(error);
      const message = error instanceof Error ? error.message : 'Failed to run AI linear nesting.';
      console.error('AI Linear Nesting Error:', error);
      res.status(status).json({ error: message });
    }
  });

  // --- Frontend Serving ---
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true, hmr: false },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve(__dirname, 'dist');
    app.use(express.static(distPath));
    app.use((_req: Request, res: Response) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
