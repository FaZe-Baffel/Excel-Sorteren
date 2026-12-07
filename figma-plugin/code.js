const THEME_COLLECTION_NAME = "Excel Sorteren UI";
const BACKEND_DEFAULT = "http://localhost:8000";
const XLSX_MIME =
  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

figma.showUI(__html__, {
  title: "Excel Sorteren",
  width: 440,
  height: 760,
  themeColors: true,
});

function send(type, data) {
  figma.ui.postMessage({ type, ...data });
}

function toHexColor(value) {
  if (!value || typeof value !== "object" || value.type === "VARIABLE_ALIAS") {
    return null;
  }
  const channel = (part) =>
    Math.max(0, Math.min(255, Math.round(part * 255)))
      .toString(16)
      .padStart(2, "0");
  return `#${channel(value.r)}${channel(value.g)}${channel(value.b)}`;
}

function toCssTokens(values) {
  const tokens = {};
  const colorNames = {
    "app/background": "--app-bg",
    "app/surface": "--app-surface",
    "app/text": "--app-text",
    "app/muted": "--app-muted",
    "app/primary": "--app-primary",
    "app/border": "--app-border",
  };
  for (const [variableName, cssName] of Object.entries(colorNames)) {
    const color = toHexColor(values[variableName]);
    if (color) tokens[cssName] = color;
  }
  if (typeof values["app/radius"] === "number") {
    tokens["--app-radius"] = `${values["app/radius"]}px`;
  }
  if (typeof values["app/font-heading"] === "string") {
    tokens["--app-font-heading"] = values["app/font-heading"];
  }
  return tokens;
}

async function getFigmaThemes() {
  const collections = await figma.variables.getLocalVariableCollectionsAsync();
  const variables = await figma.variables.getLocalVariablesAsync();
  const variablesById = new Map(variables.map((variable) => [variable.id, variable]));
  const themes = [];

  for (const collection of collections) {
    const collectionVariables = collection.variableIds
      .map((id) => variablesById.get(id))
      .filter(Boolean);
    const modes = collection.modes.map((mode) => {
      const values = {};
      for (const variable of collectionVariables) {
        const key = variable.name;
        if (!key.startsWith("app/")) continue;
        values[key] = variable.valuesByMode[mode.modeId];
      }
      return {
        id: mode.modeId,
        name: mode.name,
        tokens: toCssTokens(values),
      };
    });
    if (modes.some((mode) => Object.keys(mode.tokens).length > 0)) {
      themes.push({
        collectionId: collection.id,
        collectionName: collection.name,
        modes,
      });
    }
  }
  return themes;
}

function parseHexColor(hex) {
  const normalized = hex.replace("#", "");
  return {
    r: parseInt(normalized.slice(0, 2), 16) / 255,
    g: parseInt(normalized.slice(2, 4), 16) / 255,
    b: parseInt(normalized.slice(4, 6), 16) / 255,
    a: 1,
  };
}

async function createExampleThemeCollection() {
  const collections = await figma.variables.getLocalVariableCollectionsAsync();
  if (collections.some((collection) => collection.name === THEME_COLLECTION_NAME)) {
    throw new Error(
      `Er bestaat al een variabelencollectie "${THEME_COLLECTION_NAME}". Pas die aan in Figma en laad de variabelen opnieuw.`,
    );
  }

  const collection = figma.variables.createVariableCollection(
    THEME_COLLECTION_NAME,
  );
  const studioId = collection.modes[0].modeId;
  collection.renameMode(studioId, "Studio");
  const warmId = collection.addMode("Warm");
  const nightId = collection.addMode("Night");
  const modes = [
    {
      id: studioId,
      values: {
        background: "#f5f7fb",
        surface: "#ffffff",
        text: "#17233b",
        muted: "#64748b",
        primary: "#315efb",
        border: "#e2e8f0",
        radius: 18,
        font: "Inter",
      },
    },
    {
      id: warmId,
      values: {
        background: "#f6f0e7",
        surface: "#fffdf7",
        text: "#322b28",
        muted: "#786b62",
        primary: "#b85d3f",
        border: "#e3d6c6",
        radius: 10,
        font: "Georgia",
      },
    },
    {
      id: nightId,
      values: {
        background: "#151923",
        surface: "#202634",
        text: "#f2f4f8",
        muted: "#a9b2c4",
        primary: "#91a8ff",
        border: "#384154",
        radius: 12,
        font: "Inter",
      },
    },
  ];

  const tokenDefinitions = [
    ["app/background", "COLOR", (value) => parseHexColor(value.background)],
    ["app/surface", "COLOR", (value) => parseHexColor(value.surface)],
    ["app/text", "COLOR", (value) => parseHexColor(value.text)],
    ["app/muted", "COLOR", (value) => parseHexColor(value.muted)],
    ["app/primary", "COLOR", (value) => parseHexColor(value.primary)],
    ["app/border", "COLOR", (value) => parseHexColor(value.border)],
    ["app/radius", "FLOAT", (value) => value.radius],
    ["app/font-heading", "STRING", (value) => value.font],
  ];

  for (const [name, type, getValue] of tokenDefinitions) {
    const variable = figma.variables.createVariable(name, collection, type);
    for (const mode of modes) {
      variable.setValueForMode(mode.id, getValue(mode.values));
    }
  }
  return getFigmaThemes();
}

function ensureBackendUrl(value) {
  let url;
  try {
    url = new URL(value);
  } catch (_error) {
    throw new Error("Vul een geldige backend-URL in.");
  }
  const isLoopback =
    url.hostname === "localhost" ||
    url.hostname === "127.0.0.1" ||
    url.hostname === "[::1]";
  if (url.protocol !== "https:" && !(url.protocol === "http:" && isLoopback)) {
    throw new Error("Gebruik HTTPS, behalve voor een backend op localhost.");
  }
  return url.toString().replace(/\/+$/, "");
}

function joinMultipart(parts) {
  const totalLength = parts.reduce((total, part) => total + part.length, 0);
  const joined = new Uint8Array(totalLength);
  let offset = 0;
  for (const part of parts) {
    joined.set(part, offset);
    offset += part.length;
  }
  return joined;
}

async function processWorkbook(message) {
  const backend = ensureBackendUrl(message.backendUrl || BACKEND_DEFAULT);
  const boundary = `----FigmaExcelSorteren${Date.now()}${Math.random().toString(16).slice(2)}`;
  const encoder = new TextEncoder();
  const parts = [];
  const fields = {
    provider: message.provider,
    api_key: message.apiKey,
    base_url: message.baseUrl,
    model: message.model,
    context_rows: message.contextRows,
  };

  for (const [name, value] of Object.entries(fields)) {
    const safeValue = String(value).replace(/[\r\n]/g, "");
    parts.push(
      encoder.encode(
        `--${boundary}\r\nContent-Disposition: form-data; name="${name}"\r\n\r\n${safeValue}\r\n`,
      ),
    );
  }

  const safeFilename = message.fileName.replace(/[\r\n"]/g, "_");
  parts.push(
    encoder.encode(
      `--${boundary}\r\nContent-Disposition: form-data; name="file"; filename="${safeFilename}"\r\nContent-Type: ${XLSX_MIME}\r\n\r\n`,
    ),
  );
  parts.push(new Uint8Array(message.fileBytes));
  parts.push(encoder.encode(`\r\n--${boundary}--\r\n`));

  const response = await fetch(`${backend}/api/process`, {
    method: "POST",
    headers: { "Content-Type": `multipart/form-data; boundary=${boundary}` },
    body: joinMultipart(parts),
  });
  const contentType = response.headers.get("content-type") || "";
  const payload = contentType.includes("application/json")
    ? await response.json()
    : {};
  if (!response.ok) {
    throw new Error(payload.error || `Verwerking mislukt (HTTP ${response.status}).`);
  }

  const workbookUrl = new URL(payload.download_url, `${backend}/`).toString();
  const macroUrl = new URL(payload.macro_download_url, `${backend}/`).toString();
  const [workbookResponse, macroResponse] = await Promise.all([
    fetch(workbookUrl),
    fetch(macroUrl),
  ]);
  if (!workbookResponse.ok || !macroResponse.ok) {
    throw new Error("De downloads konden niet van de verwerkingsserver worden opgehaald.");
  }
  const [workbookBytes, macroBytes] = await Promise.all([
    workbookResponse.arrayBuffer(),
    macroResponse.arrayBuffer(),
  ]);
  send("process-result", {
    payload,
    workbookBytes: new Uint8Array(workbookBytes),
    macroBytes: new Uint8Array(macroBytes),
  });
}

figma.ui.onmessage = async (message) => {
  try {
    if (message.type === "list-figma-themes") {
      send("figma-themes", { themes: await getFigmaThemes() });
    } else if (message.type === "create-example-themes") {
      send("figma-themes", {
        themes: await createExampleThemeCollection(),
        created: true,
      });
    } else if (message.type === "process-workbook") {
      await processWorkbook(message);
    }
  } catch (error) {
    send("error", {
      requestType: message.type,
      message: error instanceof Error ? error.message : String(error),
    });
  }
};
