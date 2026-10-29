/* PowerPoint Accessibility Assistant
 * Uses the PowerPoint JavaScript API and a task-pane UI.
 * API keys are entered by the user for the current session only; never hard-code keys.
 *
 * Production security: direct browser-to-provider calls expose keys to the running add-in
 * and provider network. For a managed deployment, replace providerRequest() with your own
 * authenticated HTTPS backend and keep provider secrets on the server.
 */

/* global Office, PowerPoint */

type Provider = "gemini" | "openai";
type ImageDecision = {
  decorative: boolean;
  altText: string;
  reason?: string;
};
type JsonObject = Record<string, unknown>;
type RunOptions = {
  provider: Provider;
  apiKey: string;
  model: string;
  overwrite: boolean;
  skipExisting: boolean;
  skipDecorative: boolean;
  dryRun: boolean;
};

const DEFAULT_MODELS: Record<Provider, string> = {
  gemini: "gemini-4-argon",
  openai: "gpt-4o-mini",
};

let isRunning = false;
let cancelRequested = false;

Office.onReady()
  .then(() => {
    initializeTaskPane();
  })
  .catch((error: unknown) => {
    console.error("Office.js initialization failed:", error);
    setStatus(
      "Unable to initialize PowerPoint. Check that Office.js loaded correctly, then reload the add-in."
    );
  });

function initializeTaskPane(): void {
  byId("runButton")?.addEventListener(
    "click",
    () => void runFromUi()
  );

  byId("cancelButton")?.addEventListener("click", () => {
    cancelRequested = true;
    setStatus("Stopping after the current image...");
  });

  byId("provider")?.addEventListener(
    "change",
    updateProviderUi
  );

  byId("apiKey")?.addEventListener(
    "input",
    updateKeyStatus
  );

  byId("showKey")?.addEventListener("change", () => {
    const input = byId<HTMLInputElement>("apiKey");
    const check = byId<HTMLInputElement>("showKey");

    if (input && check) {
      input.type = check.checked ? "text" : "password";
    }
  });

  updateProviderUi();
  updateKeyStatus();

  setStatus(
    "Ready. Choose your options, then select Generate alt text."
  );
}

function byId<T extends HTMLElement = HTMLElement>(id: string): T | null {
  return document.getElementById(id) as T | null;
}

function updateProviderUi(): void {
  const provider = (byId<HTMLSelectElement>("provider")?.value || "gemini") as Provider;
  const model = byId<HTMLInputElement>("model");
  if (model && (!model.value || Object.values(DEFAULT_MODELS).includes(model.value))) {
    model.value = DEFAULT_MODELS[provider];
  }
  if (model) {
    model.placeholder = provider === "gemini"
      ? "Gemini model ID (default: gemini-4-argon)"
      : "OpenAI model ID";
  }
  const help = byId("providerHelp");
  if (help) help.textContent = provider === "gemini"
    ? "Google Gemini API. Uses gemini-4-argon by default; change the model ID if needed."
    : "OpenAI API. The default model is gpt-4o-mini.";
  updateKeyStatus();
}

function updateKeyStatus(): void {
  const key = byId<HTMLInputElement>("apiKey")?.value.trim() || "";
  const el = byId("keyStatus");
  if (el) el.textContent = key ? "API key entered for this session" : "API key required";
}

async function runFromUi(): Promise<void> {
  if (isRunning) return;
  const provider = (byId<HTMLSelectElement>("provider")?.value || "gemini") as Provider;
  const apiKey = byId<HTMLInputElement>("apiKey")?.value.trim() || "";
  const model = byId<HTMLInputElement>("model")?.value.trim() || DEFAULT_MODELS[provider];

  if (!apiKey) {
    setStatus("Enter an API key to continue. The key is not saved by this add-in.");
    byId<HTMLInputElement>("apiKey")?.focus();
    return;
  }
  if (!model) {
    setStatus("Enter a model name.");
    return;
  }

  const options: RunOptions = {
    provider, apiKey, model,
    overwrite: checked("overwrite"),
    skipExisting: checked("skipExisting"),
    skipDecorative: checked("skipDecorative"),
    dryRun: checked("previewOnly"),
  };

  isRunning = true;
  cancelRequested = false;
  setBusy(true);
  const counts = { slides: 0, images: 0, generated: 0, skippedExisting: 0, skippedDecorative: 0, failed: 0, previewed: 0 };
  try {
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items");
      await context.sync();
      counts.slides = slides.items.length;
      setProgress(0, counts.slides, "Scanning presentation…");

      for (let s = 0; s < slides.items.length; s++) {
        if (cancelRequested) break;
        const slide = slides.items[s];
        const shapes = slide.shapes;
        shapes.load("items/type,name,id,altTextDescription,altTextTitle,width,height");
        await context.sync();

        const images = shapes.items.filter(shape => shape.type === PowerPoint.ShapeType.image);
        for (let i = 0; i < images.length; i++) {
          if (cancelRequested) break;
          const image = images[i];
          counts.images++;
          const label = `Slide ${s + 1}/${counts.slides} · image ${i + 1}/${images.length}`;
          setProgress(s + 1, counts.slides, `${label}: checking image…`);

          const currentAlt = safeString(image.altTextDescription).trim();
          if (options.skipExisting && currentAlt && !options.overwrite) {
            counts.skippedExisting++;
            addLog(`${label}: skipped — alt text already exists.`);
            continue;
          }

          // Fast, conservative local heuristics. The model also classifies the image,
          // because decorative status cannot reliably be determined from shape metadata alone.
          if (options.skipDecorative && looksDecorativeByMetadata(image)) {
            counts.skippedDecorative++;
            addLog(`${label}: skipped — likely decorative based on its name or size.`);
            continue;
          }

          try {
            const imageResult = image.getImageAsBase64({ format: PowerPoint.ShapeGetImageFormatType.png });
            await context.sync();
            const dataUrl = safeString(imageResult.value);
            const base64 = dataUrl.includes(",") ? dataUrl.split(",").pop()! : dataUrl;
            if (!base64) throw new Error("PowerPoint did not return image data.");

            const decision = await describeImage(options, base64);
            if (options.skipDecorative && decision.decorative) {
              counts.skippedDecorative++;
              addLog(`${label}: skipped — AI classified it as decorative${decision.reason ? ` (${decision.reason})` : ""}.`);
              continue;
            }
            if (!decision.altText.trim()) throw new Error("The API returned empty alternative text.");

            if (options.dryRun) {
              counts.previewed++;
              addLog(`${label}: preview — ${decision.altText}`);
              continue;
            }

            image.altTextDescription = decision.altText.trim();
            image.altTextTitle = `Slide ${s + 1} image ${i + 1}`;
            await context.sync();
            counts.generated++;
            addLog(`${label}: alt text added.`);
          } catch (err) {
            counts.failed++;
            addLog(`${label}: failed — ${friendlyError(err)}`);
          }
        }
      }
    });

    const stopped = cancelRequested ? " Stopped at your request." : "";
    setStatus(`Complete.${stopped} Slides: ${counts.slides}; images checked: ${counts.images}; updated: ${counts.generated}; previewed: ${counts.previewed}; skipped (existing): ${counts.skippedExisting}; skipped (decorative): ${counts.skippedDecorative}; failed: ${counts.failed}.`);
  } catch (err) {
    setStatus(`Could not process the presentation: ${friendlyError(err)}`);
  } finally {
    isRunning = false;
    setBusy(false);
  }
}

function checked(id: string): boolean {
  return byId<HTMLInputElement>(id)?.checked ?? false;
}
function safeString(value: unknown): string {
  return typeof value === "string" ? value : "";
}

function looksDecorativeByMetadata(shape: PowerPoint.Shape): boolean {
  const name = safeString(shape.name).toLowerCase();
  const decorativeWords = /\b(decor|decoration|ornament|divider|separator|background|border|accent|flourish|confetti|texture|pattern|shape decoration)\b/;
  if (decorativeWords.test(name)) return true;

  // Extremely thin/small images are often dividers or decorative marks. This is only
  // a heuristic; do not skip based on size alone when it looks like meaningful content.
  const width = Number(shape.width);
  const height = Number(shape.height);
  if (Number.isFinite(width) && Number.isFinite(height) && width > 0 && height > 0) {
    const ratio = Math.max(width / height, height / width);
    if (ratio > 35 && Math.min(width, height) < 8) return true;
    if (width < 12 && height < 12) return true;
  }
  return false;
}

async function describeImage(options: RunOptions, base64Image: string): Promise<ImageDecision> {
  const prompt = `You are an accessibility specialist for educational PowerPoint presentations.
Inspect the image and return ONLY valid JSON with keys:
{"decorative": boolean, "altText": string, "reason": string}
Rules:
- Set decorative=true ONLY when the image conveys no meaningful information and is purely visual decoration (for example, a decorative flourish, background texture, or ornamental divider).
- Logos, screenshots, photographs, charts, diagrams, equations, tables, maps, icons with meaning, and images containing instructional text are NOT decorative.
- If uncertain, use decorative=false.
- For decorative=true, altText must be an empty string.
- For meaningful images, write concise, useful alt text for a screen-reader user. Explain the main message and important relationships in charts/diagrams. Include important embedded text only when useful. Do not begin with "Image of" or "Picture of". Do not invent details.
- Keep altText typically within 1–3 sentences, longer only when needed to explain a complex diagram.`;

  const raw = await providerRequest(options, prompt, base64Image);
  const json = extractJson(raw);
  const decorative = json.decorative === true;
  const altText = typeof json.altText === "string" ? json.altText.trim() : "";
  const reason = typeof json.reason === "string" ? json.reason.trim() : "";
  return { decorative, altText: decorative ? "" : altText, reason };
}

async function providerRequest(options: RunOptions, prompt: string, base64Image: string): Promise<string> {
  if (options.provider === "gemini") {
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(options.model)}:generateContent`;
    const response = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json", "x-goog-api-key": options.apiKey },
      body: JSON.stringify({
        contents: [{ parts: [{ text: prompt }, { inline_data: { mime_type: "image/png", data: base64Image } }] }],
        generationConfig: { temperature: 0.1, maxOutputTokens: 700, responseMimeType: "application/json" },
      }),
    });
    const payload = await readJsonResponse(response, options.provider);
    const candidates = Array.isArray(payload.candidates) ? payload.candidates : [];
    const candidate = isJsonObject(candidates[0]) ? candidates[0] : {};
    const content = isJsonObject(candidate.content) ? candidate.content : {};
    const parts = Array.isArray(content.parts) ? content.parts : [];
    const text = parts
      .filter(isJsonObject)
      .map((part) => typeof part.text === "string" ? part.text : "")
      .join("")
      .trim();
    if (!text) {
      const feedback = isJsonObject(payload.promptFeedback) ? payload.promptFeedback : {};
      const blockReason = typeof feedback.blockReason === "string" ? feedback.blockReason : "";
      const finishReason = typeof candidate.finishReason === "string" ? candidate.finishReason : "";
      const reason = blockReason
        ? `Prompt blocked: ${blockReason}.`
        : finishReason
          ? `Generation ended with reason: ${finishReason}.`
          : "The response contained no text.";
      throw new Error(`Gemini returned no text. ${reason} Check the prompt, model, and API access.`);
    }
    return text;
  }

  const response = await fetch("https://api.openai.com/v1/chat/completions", {
    method: "POST",
    headers: { "Content-Type": "application/json", "Authorization": `Bearer ${options.apiKey}` },
    body: JSON.stringify({
      model: options.model,
      temperature: 0.1,
      max_tokens: 700,
      response_format: { type: "json_object" },
      messages: [{
        role: "user",
        content: [
          { type: "text", text: prompt },
          { type: "image_url", image_url: { url: `data:image/png;base64,${base64Image}`, detail: "high" } },
        ],
      }],
    }),
  });
  const payload = await readJsonResponse(response, options.provider);
  const choices = Array.isArray(payload.choices) ? payload.choices : [];
  const choice = isJsonObject(choices[0]) ? choices[0] : {};
  const message = isJsonObject(choice.message) ? choice.message : {};
  const text = typeof message.content === "string" ? message.content.trim() : "";
  if (!text) throw new Error("OpenAI returned no text. Check the model, key, and API access.");
  return text;
}

async function readJsonResponse(response: Response, provider: Provider): Promise<JsonObject> {
  const body = await response.text();
  let payload: unknown;
  try {
    payload = body ? JSON.parse(body) : {};
  } catch {
    if (!response.ok) {
      throw new Error(`${response.status}: ${body.slice(0, 240) || response.statusText}`);
    }
    throw new Error(`${provider} returned an invalid JSON response.`);
  }
  if (!isJsonObject(payload)) {
    throw new Error(`${provider} returned an unexpected response format.`);
  }
  if (!response.ok) {
    const error = isJsonObject(payload.error) ? payload.error : {};
    const providerMessage = typeof error.message === "string"
      ? error.message
      : typeof payload.message === "string"
        ? payload.message
        : response.statusText || `HTTP ${response.status}`;
    const explanation = response.status === 401
      ? "The API key was rejected. Verify it is valid for this provider and API."
      : response.status === 403
        ? "The key or project does not have permission to use this API."
        : response.status === 404
          ? "The model was not found or is unavailable to this API key."
          : response.status === 429
            ? "The API rate limit or quota was reached."
            : "";
    // Do not include request headers or API keys in errors/logs.
    throw new Error(`${response.status}: ${explanation ? `${explanation} ` : ""}${providerMessage.slice(0, 240)}`);
  }
  return payload;
}

function isJsonObject(value: unknown): value is JsonObject {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

function extractJson(raw: string): JsonObject {
  const cleaned = raw.trim().replace(/^```(?:json)?\s*/i, "").replace(/\s*```$/, "");
  try {
    const parsed: unknown = JSON.parse(cleaned);
    if (isJsonObject(parsed)) return parsed;
  } catch {
    const start = cleaned.indexOf("{");
    const end = cleaned.lastIndexOf("}");
    if (start >= 0 && end > start) {
      const parsed: unknown = JSON.parse(cleaned.slice(start, end + 1));
      if (isJsonObject(parsed)) return parsed;
    }
  }
  throw new Error("The AI response was not a valid JSON object. Try again or change the model.");
}

function setBusy(busy: boolean): void {
  const run = byId<HTMLButtonElement>("runButton");
  const cancel = byId<HTMLButtonElement>("cancelButton");
  if (run) run.disabled = busy;
  if (cancel) cancel.disabled = !busy;
}
function setStatus(message: string): void {
  const el = byId("status");
  if (el) el.textContent = message;
  addLog(message);
}
function setProgress(current: number, total: number, message: string): void {
  const bar = byId<HTMLProgressElement>("progress");
  if (bar) { bar.max = Math.max(total, 1); bar.value = Math.min(current, total); }
  const label = byId("progressLabel");
  if (label) label.textContent = message;
}
function addLog(message: string): void {
  const log = byId("log");
  if (!log) return;
  const row = document.createElement("div");
  row.className = "log-entry";
  row.textContent = `${new Date().toLocaleTimeString()}  ${message}`;
  log.prepend(row);
  while (log.childElementCount > 100) log.lastElementChild?.remove();
}
function friendlyError(error: unknown): string {
  if (error instanceof Error) return error.message;
  return String(error);
}
