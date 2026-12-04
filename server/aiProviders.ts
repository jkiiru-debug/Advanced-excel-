import { GoogleGenAI, ThinkingLevel, Type } from '@google/genai';
import { SERVER_CONFIG } from './config.ts';

export type AIProviderId = 'gemini' | 'openai-compatible';

export interface AIUsageStats {
  totalRequests: number;
  successfulRequests: number;
  failedRequests: number;
  promptTokens: number;
  outputTokens: number;
  lastError: string | null;
  lastErrorAt: string | null;
}

const usageStats: AIUsageStats = {
  totalRequests: 0,
  successfulRequests: 0,
  failedRequests: 0,
  promptTokens: 0,
  outputTokens: 0,
  lastError: null,
  lastErrorAt: null,
};

export function getAIProviderStatus() {
  const geminiConfigured = Boolean(process.env.GEMINI_API_KEY && process.env.GEMINI_API_KEY !== 'MY_GEMINI_API_KEY');
  const openAiBaseUrl = process.env.OPENAI_COMPATIBLE_BASE_URL || '';
  const openAiKey = process.env.OPENAI_COMPATIBLE_API_KEY || '';
  const openAiConfigured = Boolean(openAiBaseUrl && openAiKey);

  return {
    geminiConfigured,
    geminiModels: [...SERVER_CONFIG.allowedGeminiModels],
    defaultGeminiModel: SERVER_CONFIG.defaultGeminiModel,
    openaiCompatibleConfigured: openAiConfigured,
    openaiCompatibleModel: openAiConfigured ? (process.env.OPENAI_COMPATIBLE_MODEL || 'gpt-4o-mini') : null,
    usage: { ...usageStats },
  };
}

function createGeminiClient(): GoogleGenAI {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey || apiKey === 'MY_GEMINI_API_KEY') {
    throw new Error('GEMINI_API_KEY is not configured on the server. Please add it in Settings > Secrets.');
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

export interface ParsedAIError {
  statusCode: number;
  statusText: string;
  message: string;
  isTransient: boolean;
  isCapacityFallback: boolean;
}

export function parseUpstreamAIError(err: unknown): ParsedAIError {
  const rawMessage = err instanceof Error ? err.message : String(err);
  let statusCode =
    typeof (err as { status?: unknown })?.status === 'number'
      ? Number((err as { status: number }).status)
      : typeof (err as { statusCode?: unknown })?.statusCode === 'number'
        ? Number((err as { statusCode: number }).statusCode)
        : 500;
  let statusText = '';
  let cleanMessage = rawMessage;

  // Unwrap structured JSON errors embedded in SDK error messages
  const jsonStart = rawMessage.indexOf('{');
  if (jsonStart !== -1) {
    try {
      const parsed = JSON.parse(rawMessage.slice(jsonStart)) as {
        error?: { code?: number; message?: string; status?: string };
      };
      if (parsed?.error) {
        if (typeof parsed.error.code === 'number') statusCode = parsed.error.code;
        if (typeof parsed.error.status === 'string') statusText = parsed.error.status;
        if (typeof parsed.error.message === 'string') cleanMessage = parsed.error.message;
      }
    } catch {
      // Keep rawMessage when not JSON
    }
  }

  const lower = `${rawMessage} ${cleanMessage} ${statusText}`.toLowerCase();

  if (statusCode === 500) {
    if (lower.includes('503') || lower.includes('unavailable') || lower.includes('high demand') || lower.includes('overloaded')) {
      statusCode = 503;
    } else if (lower.includes('429') || lower.includes('resource_exhausted')) {
      statusCode = 429;
    } else if (lower.includes('403') || lower.includes('permission_denied') || lower.includes('api_key_invalid')) {
      statusCode = 403;
    } else if (lower.includes('404') || lower.includes('not_found')) {
      statusCode = 404;
    } else if (lower.includes('400') || lower.includes('invalid_argument')) {
      statusCode = 400;
    }
  }

  const isCapacityFallback =
    statusCode === 503 ||
    statusCode === 429 ||
    lower.includes('unavailable') ||
    lower.includes('high demand') ||
    lower.includes('overloaded') ||
    lower.includes('resource_exhausted');

  const isTransient =
    isCapacityFallback ||
    statusCode === 500 ||
    statusCode === 502 ||
    statusCode === 504 ||
    lower.includes('timeout') ||
    lower.includes('econnreset') ||
    lower.includes('etimedout') ||
    lower.includes('fetch failed');

  return {
    statusCode,
    statusText,
    message: cleanMessage,
    isTransient,
    isCapacityFallback,
  };
}

export class AIProviderError extends Error {
  statusCode: number;
  retryable: boolean;
  rawSnippet?: string;

  constructor(message: string, statusCode = 500, retryable = false, rawSnippet?: string) {
    super(message);
    this.name = 'AIProviderError';
    this.statusCode = statusCode;
    this.retryable = retryable;
    this.rawSnippet = rawSnippet;
  }
}

export function extractJsonFromRawText(rawText: string): unknown {
  const trimmed = rawText.trim();
  if (!trimmed) {
    throw new AIProviderError('AI model returned an empty response.', 422, true, '');
  }

  // 1. Direct parse
  try {
    return JSON.parse(trimmed);
  } catch {
    // Continue to unwrap fences/prose
  }

  // 2. Strip markdown code fences (```json ... ``` or ``` ... ```)
  const fenceMatch = trimmed.match(/```(?:json|JSON)?\s*([\s\S]*?)\s*```/);
  if (fenceMatch && fenceMatch[1]) {
    const inner = fenceMatch[1].trim();
    try {
      return JSON.parse(inner);
    } catch {
      // Continue to bracket search
    }
  }

  // 3. Extract outermost JSON object or array from explanatory prose
  const firstObj = trimmed.indexOf('{');
  const firstArr = trimmed.indexOf('[');
  let start = -1;
  let end = -1;

  if (firstObj !== -1 && (firstArr === -1 || firstObj < firstArr)) {
    start = firstObj;
    end = trimmed.lastIndexOf('}');
  } else if (firstArr !== -1) {
    start = firstArr;
    end = trimmed.lastIndexOf(']');
  }

  if (start !== -1 && end > start) {
    const sliced = trimmed.slice(start, end + 1);
    try {
      return JSON.parse(sliced);
    } catch {
      // Fall through to error with snippet
    }
  }

  const snippet = trimmed.slice(0, 320);
  throw new AIProviderError(
    `AI response was not valid JSON (possibly truncated or malformed). Snippet: ${snippet}`,
    422,
    true,
    snippet,
  );
}

async function withRetry<T>(fn: () => Promise<T>, retries = SERVER_CONFIG.aiMaxRetries): Promise<T> {
  let lastError: unknown;
  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      return await fn();
    } catch (err) {
      lastError = err;
      const info = parseUpstreamAIError(err);
      if (!info.isTransient || attempt === retries) {
        throw err;
      }
      const jitterMs = Math.floor(Math.random() * 350);
      const backoffMs = 750 * Math.pow(2, attempt) + jitterMs;
      await new Promise((resolve) => setTimeout(resolve, backoffMs));
    }
  }
  throw lastError;
}

export interface StructuredAIRequest {
  provider?: AIProviderId;
  model?: string;
  systemInstruction: string;
  prompt: string;
  responseSchema?: Record<string, unknown>;
  maxOutputTokens?: number;
}

export interface StructuredAIResult<T> {
  data: T;
  rawText: string;
  usage: {
    promptTokens: number;
    outputTokens: number;
    totalTokens: number;
    model: string;
    provider: AIProviderId;
    fallbackUsed?: boolean;
  };
}

export async function generateStructuredJSON<T>(req: StructuredAIRequest): Promise<StructuredAIResult<T>> {
  const provider: AIProviderId = req.provider === 'openai-compatible' ? 'openai-compatible' : 'gemini';
  usageStats.totalRequests += 1;

  try {
    if (provider === 'openai-compatible') {
      const baseUrl = process.env.OPENAI_COMPATIBLE_BASE_URL;
      const apiKey = process.env.OPENAI_COMPATIBLE_API_KEY;
      const model = req.model || process.env.OPENAI_COMPATIBLE_MODEL || 'gpt-4o-mini';

      if (!baseUrl || !apiKey) {
        throw new AIProviderError(
          'OpenAI-compatible provider is not configured on the server. Set OPENAI_COMPATIBLE_BASE_URL and OPENAI_COMPATIBLE_API_KEY.',
          503,
          false,
        );
      }

      let normalizedBaseUrl: string;
      try {
        const parsedUrl = new URL(baseUrl);
        if (parsedUrl.protocol !== 'https:' && parsedUrl.protocol !== 'http:') {
          throw new Error('Invalid protocol');
        }
        const host = parsedUrl.hostname.toLowerCase();
        if (host === '169.254.169.254' || host === 'metadata.google.internal' || host.endsWith('.internal')) {
          throw new Error('Blocked metadata host');
        }
        normalizedBaseUrl = parsedUrl.toString().replace(/\/$/, '');
      } catch {
        throw new AIProviderError(
          'OPENAI_COMPATIBLE_BASE_URL must be a valid external HTTP(S) URL.',
          400,
          false,
        );
      }

      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), SERVER_CONFIG.aiTimeoutMs);

      try {
        const res = await fetch(`${normalizedBaseUrl}/chat/completions`, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            Authorization: `Bearer ${apiKey}`,
          },
          body: JSON.stringify({
            model,
            ...(req.maxOutputTokens ? { max_tokens: req.maxOutputTokens } : {}),
            response_format: { type: 'json_object' },
            messages: [
              { role: 'system', content: `${req.systemInstruction}\nReturn strictly valid JSON.` },
              { role: 'user', content: req.prompt },
            ],
          }),
          signal: controller.signal,
        });

        if (!res.ok) {
          const text = await res.text();
          throw new AIProviderError(
            `OpenAI-compatible provider error (${res.status}): ${text.slice(0, 300)}`,
            res.status,
            res.status === 429 || res.status >= 500,
          );
        }

        const json = (await res.json()) as {
          choices?: Array<{ message?: { content?: string } }>;
          usage?: { prompt_tokens?: number; completion_tokens?: number; total_tokens?: number };
        };
        const content = json.choices?.[0]?.message?.content;
        if (!content) {
          throw new AIProviderError('OpenAI-compatible provider returned an empty response.', 502, true);
        }

        const parsed = extractJsonFromRawText(content) as T;
        const promptTokens = json.usage?.prompt_tokens || 0;
        const outputTokens = json.usage?.completion_tokens || 0;
        usageStats.successfulRequests += 1;
        usageStats.promptTokens += promptTokens;
        usageStats.outputTokens += outputTokens;

        return {
          data: parsed,
          rawText: content,
          usage: {
            promptTokens,
            outputTokens,
            totalTokens: promptTokens + outputTokens,
            model,
            provider: 'openai-compatible',
          },
        };
      } finally {
        clearTimeout(timeout);
      }
    }

    // Primary Gemini provider with automatic capacity fallback across active models
    const ai = createGeminiClient();
    const allowedModels: readonly string[] = SERVER_CONFIG.allowedGeminiModels;
    const primaryModel =
      req.model && allowedModels.includes(req.model) ? req.model : SERVER_CONFIG.defaultGeminiModel;

    const candidateModels = [
      primaryModel,
      ...allowedModels.filter((m) => m !== primaryModel),
    ];

    let response: Awaited<ReturnType<typeof ai.models.generateContent>> | null = null;
    let usedModel = primaryModel;
    let lastError: unknown;

    for (let i = 0; i < candidateModels.length; i++) {
      const candidate = candidateModels[i];
      const hasNextFallback = i < candidateModels.length - 1;
      const modelRetries = hasNextFallback ? 1 : Math.min(1, SERVER_CONFIG.aiMaxRetries);
      try {
        response = await withRetry(async () => {
          return await ai.models.generateContent({
            model: candidate,
            contents: req.prompt,
            config: {
              systemInstruction: req.systemInstruction,
              responseMimeType: 'application/json',
              ...(req.maxOutputTokens ? { maxOutputTokens: req.maxOutputTokens } : {}),
              ...(req.responseSchema ? { responseSchema: req.responseSchema } : {}),
              ...(candidate === 'gemini-4-hydrogen'
                ? { thinkingConfig: { thinkingLevel: ThinkingLevel.LOW } }
                : {}),
            },
          });
        }, modelRetries);
        usedModel = candidate;
        break;
      } catch (err) {
        lastError = err;
        const info = parseUpstreamAIError(err);
        if (info.isCapacityFallback && hasNextFallback) {
          continue;
        }
        throw err;
      }
    }

    if (!response) {
      throw lastError ?? new AIProviderError('Gemini API failed to return a response.', 503, true);
    }

    const rawText = (response.text ?? '').trim();
    if (!rawText) {
      throw new AIProviderError('Gemini API returned an empty response.', 502, true);
    }

    const parsed = extractJsonFromRawText(rawText) as T;
    const promptTokens = response.usageMetadata?.promptTokenCount || 0;
    const outputTokens = response.usageMetadata?.candidatesTokenCount || 0;

    usageStats.successfulRequests += 1;
    usageStats.promptTokens += promptTokens;
    usageStats.outputTokens += outputTokens;

    return {
      data: parsed,
      rawText,
      usage: {
        promptTokens,
        outputTokens,
        totalTokens: promptTokens + outputTokens,
        model: usedModel,
        provider: 'gemini',
        ...(usedModel !== primaryModel ? { fallbackUsed: true } : {}),
      },
    };
  } catch (error) {
    usageStats.failedRequests += 1;
    const info = parseUpstreamAIError(error);
    usageStats.lastError = info.message;
    usageStats.lastErrorAt = new Date().toISOString();

    if (error instanceof AIProviderError) {
      throw error;
    }

    if (info.statusCode === 503) {
      throw new AIProviderError(
        'The AI model is temporarily experiencing high demand. Automatic retries and model fallback also hit capacity limits—please wait a few seconds and try again.',
        503,
        true,
      );
    }
    if (info.statusCode === 429) {
      throw new AIProviderError(
        'AI request quota or rate limit exceeded (429). Please wait briefly or check your billing-enabled API key in Settings > Secrets.',
        429,
        true,
      );
    }
    if (info.statusCode === 403 || info.message.toLowerCase().includes('api_key_invalid')) {
      throw new AIProviderError(
        'Gemini API access denied. Please verify your API key in the Settings > Secrets panel.',
        403,
        false,
      );
    }
    throw new AIProviderError(info.message || 'AI generation failed.', info.statusCode, info.isTransient);
  }
}

export { Type };
