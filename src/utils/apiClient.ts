import { auth } from '../firebase';

export async function apiRequest<T>(
  endpoint: string,
  options?: {
    method?: 'GET' | 'POST' | 'PUT' | 'DELETE';
    body?: unknown;
  },
): Promise<T> {
  const headers: Record<string, string> = {
    'Content-Type': 'application/json',
  };

  if (auth?.currentUser) {
    try {
      const token = await auth.currentUser.getIdToken();
      if (token) {
        headers.Authorization = `Bearer ${token}`;
      }
    } catch {
      // Proceed without token if refresh fails
    }
  }

  const controller = new AbortController();
  const timeoutId = setTimeout(() => controller.abort(), 55000);

  let response: Response;
  try {
    response = await fetch(endpoint, {
      method: options?.method || 'GET',
      headers,
      signal: controller.signal,
      ...(options?.body !== undefined ? { body: JSON.stringify(options.body) } : {}),
    });
  } catch (err) {
    if (err instanceof Error && err.name === 'AbortError') {
      throw new Error('Request timed out while waiting for the AI server. Please retry.');
    }
    throw err;
  } finally {
    clearTimeout(timeoutId);
  }

  const contentType = response.headers.get('content-type') || '';
  const rawText = await response.text();
  const trimmed = rawText.trim();

  if (!contentType.toLowerCase().includes('application/json')) {
    console.error('[apiClient] Non-JSON response received from API endpoint:', {
      url: endpoint,
      status: response.status,
      contentType: contentType || '(missing)',
      bodyPreview: trimmed.slice(0, 200),
    });
  }

  let parsed: (T & { error?: string; rawSnippet?: string }) | null = null;

  if (trimmed) {
    try {
      parsed = JSON.parse(trimmed) as T & { error?: string; rawSnippet?: string };
    } catch {
      parsed = null;
    }
  }

  if (!response.ok) {
    const rawSnippet = typeof parsed?.rawSnippet === 'string' ? parsed.rawSnippet : undefined;
    if (rawSnippet) {
      console.warn('[apiClient] Diagnostic model snippet:', rawSnippet);
    }
    let msg = parsed?.error || '';
    if (typeof msg === 'string' && msg.trim().startsWith('{')) {
      try {
        const inner = JSON.parse(msg) as { error?: { message?: string } };
        if (inner?.error?.message) msg = inner.error.message;
      } catch {
        // Keep original message
      }
    }
    if (!msg) {
      msg = trimmed.startsWith('<')
        ? `Request failed with status ${response.status} (unexpected HTML response from server/proxy).`
        : trimmed.slice(0, 220) || `Request failed with status ${response.status}`;
    }
    throw new Error(msg);
  }

  if (!parsed) {
    if (!trimmed) {
      throw new Error('Server returned an empty response instead of JSON. Please retry.');
    }
    if (trimmed.startsWith('<') || contentType.toLowerCase().includes('text/html')) {
      throw new Error('Received an unexpected HTML page instead of API JSON. Please refresh and retry.');
    }
    throw new Error(`Server returned malformed JSON: ${trimmed.slice(0, 160)}`);
  }

  return parsed;
}
