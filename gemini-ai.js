/* PRL Scan v2.0 — Módulo Google Gemini API (lectura de placas + búsqueda de manuales)
 * La clave API se guarda exclusivamente en localStorage de este navegador y se envía solo por cabecera x-goog-api-key.
 */
(function (global) {
  "use strict";

  const API_BASE = "https://generativelanguage.googleapis.com/v1beta";
  const DEFAULT_MODEL = "gemini-4-hydrogen";

  // Orden de preferencia para autoselección de modelos rápidos multimodales
  const PREFERRED_MODELS = [
    "gemini-4-hydrogen",
    "gemini-3.8-flash",
    "gemini-3.6-flash",
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-2.5-flash-lite",
    "gemini-4-carbon",
    "gemini-4-argon",
    "gemini-4-neon"
  ];

  // Cadenas LITERALES de Hoja1!C1:C6 (el índice 1..6 garantiza 0 errores de validación en Excel)
  const EXACT_MACHINE_TYPES = [
    "EQUIPO FIJO O PORTÁTIL (TORNO, BRAZO ROBOT, RADIAL,...)",
    "EQUIPO FIJO ELEVACIÓN CARGAS (MONTACARGAS, MAQUINILLO, ELEVADOR COCHE, GRÚA TORRE,...)",
    "EQUIPO FIJO ELEVACIÓN CARGAS Y PERSONAS (ASCENSOR, ANDAMIO MOTORIZADO,...)",
    "EQUIPO MÓVIL (QUE SE DESPLAZA) (VEHÍCULOS, DUMPER, MAQUINARIA AGRICOLA,...)",
    "EQUIPO MÓVIL ELEVACIÓN DE CARGAS (PUENTE GRÚA, GRÚA AUTOCARGANTE,...)",
    "EQUIPO MÓVIL ELEVACIÓN DE CARGAS CON ELEVACIÓN O TRANSPORTE DE PERSONAS (CARRETILLA ELEVADORA, "
  ];

  function isUsableVisionModel(id) {
    const low = id.toLowerCase();
    if (!low.startsWith("gemini-")) return false;
    const blocked = [
      "tts", "live", "image", "embedding", "aqa", "veo", "imagen",
      "transcribe", "translate", "robotics", "computer-use", "audio", "omni"
    ];
    return !blocked.some(b => low.includes(b));
  }

  function parseErrorMessage(status, bodyText) {
    try {
      const parsed = JSON.parse(bodyText);
      const msg = parsed?.error?.message || "";
      if (status === 400 && /api key/i.test(msg)) {
        return "La clave API no es válida. Revísala en Google AI Studio y vuelve a pegarla.";
      }
      if (status === 403) {
        return "Clave sin permisos o restringida (403). Crea una clave nueva en Google AI Studio (aistudio.google.com).";
      }
      if (status === 429) {
        return "Has alcanzado el límite momentáneo de peticiones gratuitas (429). Espera unos segundos y reintenta.";
      }
      if (status === 404) {
        return "El modelo seleccionado no está disponible para esta clave (404). Pulsa 'Guardar y probar' en Ajustes de IA para autoseleccionar uno activo.";
      }
      if (status === 503) {
        return "El servicio de Gemini está saturado temporalmente (503). Reintenta en unos segundos.";
      }
      return msg || `Error HTTP ${status} de Gemini API.`;
    } catch (_) {
      return `Error HTTP ${status} al conectar con Google Gemini API.`;
    }
  }

  async function listAvailableModels(apiKey) {
    const cleanKey = String(apiKey || "").trim();
    if (!cleanKey) throw new Error("Introduce una clave API de Google Gemini.");

    const resp = await fetch(`${API_BASE}/models?pageSize=100`, {
      method: "GET",
      headers: { "x-goog-api-key": cleanKey }
    });
    const text = await resp.text();
    if (!resp.ok) {
      throw new Error(parseErrorMessage(resp.status, text));
    }

    const data = JSON.parse(text);
    const models = (data.models || [])
      .filter(m => Array.isArray(m.supportedGenerationMethods) && m.supportedGenerationMethods.includes("generateContent"))
      .map(m => ({
        id: String(m.name || "").replace(/^models\//, ""),
        displayName: m.displayName || String(m.name || "").replace(/^models\//, "")
      }))
      .filter(m => isUsableVisionModel(m.id));

    // Ordenar: primero los preferidos en orden, luego el resto alfabéticamente descendente
    models.sort((a, b) => {
      const ia = PREFERRED_MODELS.indexOf(a.id);
      const ib = PREFERRED_MODELS.indexOf(b.id);
      if (ia >= 0 && ib >= 0) return ia - ib;
      if (ia >= 0) return -1;
      if (ib >= 0) return 1;
      return b.id.localeCompare(a.id);
    });

    return models;
  }

  async function testAndDiscoverModels(apiKey, preferredModel) {
    const models = await listAvailableModels(apiKey);
    if (!models.length) {
      throw new Error("La clave conectó, pero no devolvió modelos compatibles con lectura de imágenes.");
    }
    const chosen =
      models.find(m => m.id === preferredModel)?.id ||
      models[0].id;
    return { models, chosenModel: chosen };
  }

  async function callGenerateContent(apiKey, model, payload) {
    const cleanKey = String(apiKey || "").trim();
    if (!cleanKey) throw new Error("No hay clave API de Gemini configurada.");
    const targetModel = model || DEFAULT_MODEL;

    const resp = await fetch(
      `${API_BASE}/models/${encodeURIComponent(targetModel)}:generateContent`,
      {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-goog-api-key": cleanKey
        },
        body: JSON.stringify(payload)
      }
    );

    const text = await resp.text();
    if (!resp.ok) {
      const err = new Error(parseErrorMessage(resp.status, text));
      err.status = resp.status;
      err.rawBody = text;
      throw err;
    }
    return JSON.parse(text);
  }

  function extractBase64FromDataUrl(dataUrl) {
    const str = String(dataUrl || "");
    const m = str.match(/^data:([^;]+);base64,(.+)$/);
    if (m) {
      return { mimeType: m[1] || "image/jpeg", data: m[2] };
    }
    return { mimeType: "image/jpeg", data: str };
  }

  function extractJsonObject(rawText) {
    let s = String(rawText || "").trim();
    // Eliminar posibles bloques markdown ```json ... ```
    s = s.replace(/^```(?:json)?\s*/i, "").replace(/\s*```$/i, "").trim();
    const firstBrace = s.indexOf("{");
    const lastBrace = s.lastIndexOf("}");
    if (firstBrace >= 0 && lastBrace > firstBrace) {
      s = s.slice(firstBrace, lastBrace + 1);
    }
    return JSON.parse(s);
  }

  function normalizeConfidence(val) {
    const v = String(val || "").toLowerCase();
    if (v.includes("alt") || v === "high") return "alta";
    if (v.includes("med")) return "media";
    return "baja";
  }

  /**
   * Analiza fotos de placa y/o equipo de trabajo y devuelve propuesta estructurada para revisión humana.
   */
  async function analyzeMachinePhotos(apiKey, model, photos, context) {
    if (!Array.isArray(photos) || !photos.length) {
      throw new Error("Añade al menos una fotografía (de placa o general) antes de analizar.");
    }

    // Priorizar fotos de placa y general (máx. 3 imágenes para rapidez y ahorro de cuota)
    const priority = { placa: 0, general: 1, detalle: 2, contexto: 3 };
    const sorted = [...photos]
      .sort((a, b) => (priority[a.kind] ?? 9) - (priority[b.kind] ?? 9))
      .slice(0, 3);

    const photoDescriptions = sorted
      .map((p, idx) => `Imagen ${idx + 1}: tipo "${p.kind || "foto"}"`)
      .join(", ");

    const promptText = `Eres un técnico superior de Prevención de Riesgos Laborales (PRL) en España experto en el RD 1215/1997 y lectura de placas de características de maquinaria industrial.

Analiza estas fotografías (${photoDescriptions}) de una misma máquina o equipo de trabajo.
${context?.existingName ? `Contexto opcional ya anotado por el técnico: "${context.existingName}".` : ""}

Extrae SOLO lo que puedas leer o deducir con rigor de las fotos. Si un dato no aparece o es ilegible, devuelve cadena vacía "" (nunca inventes números de serie ni años).

Para "machineTypeIndex", elige el número del 1 al 6 que mejor clasifique el equipo (o 0 si no es posible saberlo por las fotos):
1 = EQUIPO FIJO O PORTÁTIL (torno, fresadora, taladro, brazo robot, radial, compresor, prensa, sierra, soldadora...)
2 = EQUIPO FIJO ELEVACIÓN CARGAS (montacargas, maquinillo, elevador de coches, grúa torre, polipasto fijo...)
3 = EQUIPO FIJO ELEVACIÓN CARGAS Y PERSONAS (ascensor, andamio motorizado...)
4 = EQUIPO MÓVIL QUE SE DESPLAZA (vehículos, dumper, maquinaria agrícola, transpaleta eléctrica de conductor acompañante sin elevación de personas...)
5 = EQUIPO MÓVIL ELEVACIÓN DE CARGAS (puente grúa, grúa autocargante, grúa móvil...)
6 = EQUIPO MÓVIL ELEVACIÓN DE CARGAS CON ELEVACIÓN O TRANSPORTE DE PERSONAS (carretilla elevadora, plataforma elevadora PEMP, manipulador telescópico...)

Para "ceChassis":
- "SI" SOLO si ves claramente el logotipo de marcado CE en la placa o chasis.
- "NO SE PUDO VER/COMPROBAR" si no aparece o no se distingue en las fotos.

Para "authRequired" (¿Se necesita autorización de uso según RD 1215/97?):
- "SI" para equipos móviles automotores, carretillas, plataformas elevadoras, puentes grúa, grúas, equipos de elevación o maquinaria peligrosa de uso restringido.
- "NO" para equipos portátiles simples o fijos básicos sin requerimiento específico.
- "" si no es posible determinarlo con estas fotos.

Para "configuration":
- "SIMPLE" si es una máquina individual estándar, "COMPUESTA" si se aprecia una línea/conjunto de máquinas interconectadas, o "" si no se distingue.

Devuelve ÚNICAMENTE un objeto JSON válido con esta estructura exacta:
{
  "name": "Nombre claro de la máquina en castellano (ej. Carretilla elevadora eléctrica, Torno paralelo)",
  "manufacturer": "Marca o fabricante exacto leído en la placa",
  "model": "Modelo / tipo exacto leído en la placa",
  "serial": "Número de serie / S/N / Fabricación leído literalmente",
  "yearFab": "Año de fabricación de 4 dígitos (ej. 2018) o vacío",
  "machineTypeIndex": 1,
  "configuration": "SIMPLE",
  "ceChassis": "SI",
  "authRequired": "SI",
  "extraSpecs": "Otros datos útiles de la placa: potencia kW, tensión V, Hz, masa kg, capacidad de carga, organismo notificado CE o notas de legibilidad",
  "summary": "Resumen breve en 1 frase de lo identificado o avisos si la placa tiene brillos/desgaste",
  "confidence": {
    "name": "alta|media|baja",
    "manufacturer": "alta|media|baja",
    "model": "alta|media|baja",
    "serial": "alta|media|baja",
    "yearFab": "alta|media|baja",
    "machineType": "alta|media|baja",
    "ceChassis": "alta|media|baja",
    "authRequired": "alta|media|baja"
  }
}`;

    const parts = [{ text: promptText }];
    sorted.forEach(p => {
      const { mimeType, data } = extractBase64FromDataUrl(p.data);
      parts.push({
        inline_data: {
          mime_type: mimeType,
          data
        }
      });
    });

    const payload = {
      contents: [{ role: "user", parts }],
      generationConfig: {
        temperature: 0.1,
        responseMimeType: "application/json"
      }
    };

    const rawResp = await callGenerateContent(apiKey, model, payload);
    const candidate = rawResp?.candidates?.[0];
    const respText = (candidate?.content?.parts || [])
      .map(p => p.text || "")
      .join("\n")
      .trim();

    if (!respText) {
      throw new Error("Gemini no devolvió texto interpretable para estas imágenes. Prueba con una foto más nítida de la placa.");
    }

    const parsed = extractJsonObject(respText);
    const idx = Number(parsed.machineTypeIndex);
    const machineType = (idx >= 1 && idx <= 6) ? EXACT_MACHINE_TYPES[idx - 1] : "";

    const rawYear = String(parsed.yearFab || "").trim();
    const yearMatch = rawYear.match(/\b(19\d{2}|20\d{2})\b/);
    const yearFab = yearMatch ? yearMatch[1] : "";

    const rawCe = String(parsed.ceChassis || "").trim().toUpperCase();
    const ceChassis = ["SI", "NO", "NO PROCEDE", "NO SE PUDO VER/COMPROBAR"].includes(rawCe) ? rawCe : "";

    const rawAuth = String(parsed.authRequired || "").trim().toUpperCase();
    const authRequired = ["SI", "NO"].includes(rawAuth) ? rawAuth : "";

    const rawCfg = String(parsed.configuration || "").trim().toUpperCase();
    const configuration = ["SIMPLE", "COMPUESTA", "NO CHECKLIST"].includes(rawCfg) ? rawCfg : "";

    const conf = parsed.confidence || {};

    return {
      modelUsed: model || DEFAULT_MODEL,
      analyzedAt: new Date().toISOString(),
      photoCount: sorted.length,
      summary: String(parsed.summary || "").trim(),
      extraSpecs: String(parsed.extraSpecs || "").trim(),
      fields: {
        name: String(parsed.name || "").trim(),
        manufacturer: String(parsed.manufacturer || "").trim(),
        model: String(parsed.model || "").trim(),
        serial: String(parsed.serial || "").trim(),
        yearFab,
        machineType,
        configuration,
        ceChassis,
        authRequired
      },
      confidence: {
        name: normalizeConfidence(conf.name),
        manufacturer: normalizeConfidence(conf.manufacturer),
        model: normalizeConfidence(conf.model),
        serial: normalizeConfidence(conf.serial),
        yearFab: normalizeConfidence(conf.yearFab),
        machineType: normalizeConfidence(conf.machineType),
        configuration: normalizeConfidence(conf.configuration || "media"),
        ceChassis: normalizeConfidence(conf.ceChassis),
        authRequired: normalizeConfidence(conf.authRequired)
      }
    };
  }

  /**
   * Busca manuales de instrucciones en castellano / fichas técnicas PDF usando Gemini con Google Search grounding.
   */
  async function searchManuals(apiKey, model, eq) {
    const queryParts = [eq.manufacturer, eq.model, eq.name].map(s => String(s || "").trim()).filter(Boolean);
    if (!queryParts.length) {
      throw new Error("Rellena al menos Fabricante, Modelo o Nombre de la máquina antes de buscar el manual.");
    }

    const machineDesc = queryParts.join(" ");
    const prompt = `Busca en internet el manual de instrucciones oficial en castellano (preferiblemente PDF) y/o ficha técnica para la máquina industrial: "${machineDesc}".
${eq.yearFab ? `Año aproximado de fabricación: ${eq.yearFab}.` : ""}

Indica de forma muy breve (3-5 líneas máximo en castellano) qué documentación oficial aparece disponible en línea y menciona si existe manual en español o ficha del fabricante. Prioriza fuentes oficiales del fabricante o distribuidores técnicos fiables.`;

    const payload = {
      contents: [{ role: "user", parts: [{ text: prompt }] }],
      tools: [{ google_search: {} }],
      generationConfig: { temperature: 0.2 }
    };

    let rawResp;
    let modelUsed = model || DEFAULT_MODEL;
    try {
      rawResp = await callGenerateContent(apiKey, modelUsed, payload);
    } catch (err) {
      // Si el modelo elegido no soporta google_search grounding, reintentar con gemini-4-hydrogen
      if (modelUsed !== DEFAULT_MODEL && (err.status === 400 || err.status === 404)) {
        modelUsed = DEFAULT_MODEL;
        rawResp = await callGenerateContent(apiKey, modelUsed, payload);
      } else {
        throw err;
      }
    }

    const candidate = rawResp?.candidates?.[0];
    const summaryText = (candidate?.content?.parts || [])
      .map(p => p.text || "")
      .join("\n")
      .trim();

    const links = [];
    const seenUrls = new Set();

    const chunks = candidate?.groundingMetadata?.groundingChunks || [];
    chunks.forEach(ch => {
      const uri = ch?.web?.uri;
      const title = ch?.web?.title || uri;
      if (uri && !seenUrls.has(uri)) {
        seenUrls.add(uri);
        links.push({ title, url: uri, source: "Gemini Search" });
      }
    });

    // Extraer también posibles URLs directas si el modelo citó alguna en el texto
    const urlMatches = summaryText.match(/https?:\/\/[^\s)>"']+/g) || [];
    urlMatches.forEach(u => {
      const clean = u.replace(/[.,;]+$/, "");
      if (!seenUrls.has(clean)) {
        seenUrls.add(clean);
        links.push({ title: clean, url: clean, source: "Enlace citado" });
      }
    });

    const queriesUsed = candidate?.groundingMetadata?.webSearchQueries || [];

    return {
      modelUsed,
      summary: summaryText,
      links,
      queriesUsed
    };
  }

  /**
   * Genera URLs de búsqueda directa en Google (funciona 100% sin clave API).
   */
  function buildDirectGoogleUrls(eq) {
    const core = [eq.manufacturer, eq.model, eq.name]
      .map(s => String(s || "").trim())
      .filter(Boolean)
      .join(" ");
    const base = core || "maquinaria industrial";
    const qPdf = `${base} manual instrucciones castellano OR español filetype:pdf`;
    const qSpec = `${base} ficha técnica OR manual usuario`;
    return {
      pdfUrl: "https://www.google.com/search?q=" + encodeURIComponent(qPdf),
      specUrl: "https://www.google.com/search?q=" + encodeURIComponent(qSpec),
      queryPreview: base
    };
  }

  global.PRLGeminiAI = {
    DEFAULT_MODEL,
    PREFERRED_MODELS,
    testAndDiscoverModels,
    analyzeMachinePhotos,
    searchManuals,
    buildDirectGoogleUrls
  };
})(window);
