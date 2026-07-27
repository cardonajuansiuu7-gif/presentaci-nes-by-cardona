import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";

export const runtime = "nodejs";
export const maxDuration = 60;

// ---------- TEMAS VISUALES (como el "Elige un tema" de Gamma) ----------
const THEME_PALETTES = {
  dorado: {
    accent: "C9A227", accentLight: "E8D48A",
    themes: [
      { bg: "FFFFFF", ink: "1A1A1A", muted: "6B7280", numTint: "F0EDE6", pillBg: "1B2430", pillText: "FFFFFF" },
      { bg: "F7F3EA", ink: "1A1A1A", muted: "6B7280", numTint: "EFE7D2", pillBg: "1B2430", pillText: "FFFFFF" },
      { bg: "1B2430", ink: "FFFFFF", muted: "C7CCD4", numTint: "24344A", pillBg: "C9A227", pillText: "1B2430" },
    ],
    coverBg: "1B2430",
  },
  editorial: {
    accent: "1D4ED8", accentLight: "93C5FD",
    themes: [
      { bg: "FFFFFF", ink: "111827", muted: "6B7280", numTint: "EEF2FF", pillBg: "111827", pillText: "FFFFFF" },
      { bg: "F1F5F9", ink: "111827", muted: "6B7280", numTint: "E2E8F0", pillBg: "111827", pillText: "FFFFFF" },
      { bg: "0F172A", ink: "FFFFFF", muted: "CBD5E1", numTint: "1E293B", pillBg: "1D4ED8", pillText: "FFFFFF" },
    ],
    coverBg: "0F172A",
  },
  minimal: {
    accent: "111111", accentLight: "9CA3AF",
    themes: [
      { bg: "FFFFFF", ink: "111111", muted: "6B7280", numTint: "F5F5F5", pillBg: "111111", pillText: "FFFFFF" },
      { bg: "FAFAFA", ink: "111111", muted: "6B7280", numTint: "EFEFEF", pillBg: "111111", pillText: "FFFFFF" },
      { bg: "FFFFFF", ink: "111111", muted: "6B7280", numTint: "F0F0F0", pillBg: "111111", pillText: "FFFFFF" },
    ],
    coverBg: "111111",
  },
  vibrante: {
    accent: "E11D48", accentLight: "FDA4AF",
    themes: [
      { bg: "FFFFFF", ink: "1A1A1A", muted: "6B7280", numTint: "FFE4E6", pillBg: "1A1A1A", pillText: "FFFFFF" },
      { bg: "FFF1F2", ink: "1A1A1A", muted: "6B7280", numTint: "FECDD3", pillBg: "1A1A1A", pillText: "FFFFFF" },
      { bg: "1A1A1A", ink: "FFFFFF", muted: "D4D4D4", numTint: "2A2A2A", pillBg: "E11D48", pillText: "FFFFFF" },
    ],
    coverBg: "1A1A1A",
  },
};

// ---------- ESTILOS DE IMAGEN IA (modelo Pollinations + instrucción para Gemini) ----------
const IMAGE_STYLES = {
  realista: {
    label: "Realista",
    model: "flux-realism",
    geminiHint: "estilo FOTORREALISTA: como una fotografia real tomada con camara profesional, iluminacion natural, alto detalle, nada de ilustracion ni dibujo",
    suffix: "photorealistic, professional photography, natural lighting, high detail, realistic",
  },
  animado: {
    label: "Animado",
    model: "flux-anime",
    geminiHint: "estilo ANIMADO / cartoon: como un fotograma de pelicula animada o anime, colores vivos y saturados, trazos limpios, expresivo",
    suffix: "vibrant animated cartoon style, anime, clean bold outlines, saturated colors, expressive",
  },
  comic: {
    label: "Comic",
    model: "flux",
    geminiHint: "estilo COMIC / novela grafica: como una portada de comic o ilustracion editorial, lineas de tinta marcadas, sombreado dramatico, colores intensos, composicion heroica y dinamica",
    suffix: "epic comic book illustration, graphic novel cover art, bold ink outlines, dramatic dynamic lighting, vibrant saturated colors, dynamic heroic composition",
  },
  digital: {
    label: "Arte digital",
    model: "turbo",
    geminiHint: "estilo ARTE DIGITAL moderno: ilustracion digital estilizada, pinceladas visibles, paleta de color llamativa, look de portada artistica",
    suffix: "modern digital painting, stylized illustration, vibrant color palette, trending digital art",
  },
};

const TRANSITION_SETS = {
  suave: ["fade", "dissolve", "pull", "cut"],
  dinamico: ["push", "wipe", "wheel", "blinds", "checker", "cover", "comb"],
  variado: ["fade", "push", "wipe", "cover", "pull", "circle", "dissolve", "newsflash", "wheel", "blinds", "checker", "comb", "plus", "wedge", "strips", "diamond", "split"],
  aleatorio: ["fade", "push", "wipe", "cover", "pull", "circle", "dissolve", "newsflash", "wheel", "blinds", "checker", "comb", "plus", "wedge", "strips", "diamond", "split", "cut"],
};

async function generateOutline(topic, count, styleInfo, imageMode) {
  const key = process.env.GEMINI_API_KEY;
  if (!key) {
    throw new Error("Falta configurar GEMINI_API_KEY en las variables de entorno del proyecto.");
  }

  const imagePromptRule =
    imageMode === "ai"
      ? `"imagePrompt" siempre en inglés, describiendo una escena visual concreta y detallada (sujeto, accion, ambiente, composicion) en ${styleInfo.geminiHint}. No describas texto, diagramas ni logos.`
      : `"imagePrompt" siempre en inglés, describiendo una escena visual concreta y realista relacionada, para usarse como respaldo si no se encuentra una foto real.`;

  const prompt = `Eres un experto diseñador de presentaciones. Crea el contenido para una presentación de PowerPoint sobre: "${topic}".

Genera exactamente ${count} diapositivas de contenido (sin contar la portada).
Responde SOLO con un JSON válido, sin texto adicional, con esta forma exacta:

{
  "title": "Título principal corto y llamativo",
  "subtitle": "Subtítulo de una línea",
  "coverEntity": "el nombre en inglés de UNA entidad conocida que represente bien el tema general, para la foto de fondo de la portada",
  "slides": [
    {
      "title": "Título de la diapositiva (corto)",
      "bullets": [
        { "lead": "2-4 palabras clave, en negrita, que resuman el punto", "rest": "el resto de la frase, en cursiva, con el detalle o contexto (máximo 10 palabras)" }
      ],
      "imagePrompt": "descripción visual en inglés para generar la imagen relacionada",
      "imageEntity": "nombre en inglés de UNA entidad conocida principal para esta diapositiva. Solo el nombre propio.",
      "imageEntity2": "nombre en inglés de UNA SEGUNDA entidad conocida distinta y relacionada. Solo el nombre propio.",
      "imageCaption": "nombre corto para mostrar como leyenda sobre la foto principal (ej: 'Lionel Messi' o 'Estadio Lusail')"
    }
  ]
}

Reglas:
- Cada diapositiva debe tener entre 3 y 5 bullets, cada uno con "lead" (2-4 palabras) y "rest" (hasta 10 palabras).
- ${imagePromptRule}
- "imageEntity" e "imageEntity2" deben ser SOLO nombres propios conocidos, nunca frases, y distintos entre sí.
- "imageCaption" corto (máx 4 palabras), en español.
- El array "slides" debe tener exactamente ${count} elementos.`;

  const maxRetries = 3;
  let lastError;

  for (let attempt = 1; attempt <= maxRetries; attempt++) {
    try {
      const res = await fetch(
        `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.1-flash-lite:generateContent?key=${key}`,
        {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig: { temperature: 0.9, responseMimeType: "application/json" },
          }),
        }
      );

      if (!res.ok) {
        const errText = await res.text().catch(() => "");
        if ((res.status === 503 || res.status === 429) && attempt < maxRetries) {
          lastError = new Error(`La IA de contenido (Gemini) respondió con error ${res.status}. ${errText.slice(0, 200)}`);
          await new Promise((r) => setTimeout(r, attempt * 1500));
          continue;
        }
        throw new Error(`La IA de contenido (Gemini) respondió con error ${res.status}. ${errText.slice(0, 200)}`);
      }

      const data = await res.json();
      const text = data?.candidates?.[0]?.content?.parts?.[0]?.text;
      if (!text) throw new Error("Gemini no devolvió contenido utilizable.");

      const cleaned = text.trim().replace(/^```json\s*|```$/g, "");
      let outline;
      try {
        outline = JSON.parse(cleaned);
      } catch {
        throw new Error("No se pudo interpretar el contenido generado por la IA.");
      }

      if (!Array.isArray(outline.slides) || outline.slides.length === 0) {
        throw new Error("La IA no generó diapositivas válidas.");
      }

      return outline;
    } catch (err) {
      lastError = err;
      if (attempt === maxRetries) throw lastError;
    }
  }

  throw lastError;
}

function fetchWithTimeout(url, options = {}, ms = 15000) {
  const controller = new AbortController();
  const id = setTimeout(() => controller.abort(), ms);
  return fetch(url, { ...options, signal: controller.signal }).finally(() => clearTimeout(id));
}

const WIKI_UA = "SlideDeckBot/1.0 (presentaciones automaticas; contacto: no-reply@vercel.app)";

async function fetchAsBase64(url, ms, headers = {}) {
  try {
    const res = await fetchWithTimeout(url, { headers }, ms);
    if (!res.ok) return null;
    const buf = Buffer.from(await res.arrayBuffer());
    if (buf.length < 800) return null;
    const contentType = res.headers.get("content-type") || "image/jpeg";
    return `data:${contentType};base64,${buf.toString("base64")}`;
  } catch {
    return null;
  }
}

async function aiImage(prompt, seed, styleInfo) {
  const fullPrompt = styleInfo?.suffix ? `${prompt}, ${styleInfo.suffix}` : prompt;
  const modelName = styleInfo?.model || "flux";
  const build = (s, m) =>
    `https://image.pollinations.ai/prompt/${encodeURIComponent(fullPrompt)}?width=1280&height=960&nologo=true&model=${m}&seed=${s}&enhance=true`;
  let img = await fetchAsBase64(build(seed, modelName), 25000);
  if (!img) img = await fetchAsBase64(build(seed + 1000, modelName), 25000);
  // Si el modelo elegido falla del todo, respaldo con "flux" (el más confiable)
  if (!img && modelName !== "flux") {
    img = await fetchAsBase64(build(seed + 2000, "flux"), 25000);
  }
  return img;
}

async function wikipediaPageImage(entity) {
  try {
    const searchUrl = `https://en.wikipedia.org/w/api.php?action=query&list=search&srsearch=${encodeURIComponent(entity)}&srlimit=1&format=json&origin=*`;
    const searchRes = await fetchWithTimeout(searchUrl, { headers: { "User-Agent": WIKI_UA } }, 10000);
    if (!searchRes.ok) return null;
    const searchData = await searchRes.json();
    const pageTitle = searchData?.query?.search?.[0]?.title;
    if (!pageTitle) return null;

    const imgUrl = `https://en.wikipedia.org/w/api.php?action=query&titles=${encodeURIComponent(pageTitle)}&prop=pageimages&pithumbsize=1280&format=json&origin=*`;
    const imgRes = await fetchWithTimeout(imgUrl, { headers: { "User-Agent": WIKI_UA } }, 10000);
    if (!imgRes.ok) return null;
    const imgData = await imgRes.json();
    const pages = imgData?.query?.pages;
    if (!pages) return null;
    const page = Object.values(pages)[0];
    const thumb = page?.thumbnail?.source;
    if (!thumb) return null;

    return fetchAsBase64(thumb, 12000, { "User-Agent": WIKI_UA });
  } catch {
    return null;
  }
}

async function commonsSearch(term) {
  try {
    const searchUrl = `https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrsearch=${encodeURIComponent(term)}&gsrnamespace=6&gsrlimit=5&prop=imageinfo&iiprop=url&iiurlwidth=1280&format=json&origin=*`;
    const res = await fetchWithTimeout(searchUrl, { headers: { "User-Agent": WIKI_UA } }, 10000);
    if (!res.ok) return null;
    const data = await res.json();
    const pages = data?.query?.pages;
    if (!pages) return null;
    for (const p of Object.values(pages)) {
      const imgUrl = p?.imageinfo?.[0]?.thumburl || p?.imageinfo?.[0]?.url;
      if (!imgUrl) continue;
      const b64 = await fetchAsBase64(imgUrl, 12000, { "User-Agent": WIKI_UA });
      if (b64) return b64;
    }
    return null;
  } catch {
    return null;
  }
}

async function getOneImage(entity, aiPrompt, mode, seed, styleInfo) {
  if (mode === "search") {
    if (entity) {
      const wiki = await wikipediaPageImage(entity);
      if (wiki) return wiki;
      const commons = await commonsSearch(entity);
      if (commons) return commons;
    }
    return null;
  }
  // mode === "ai": siempre generar con el estilo elegido, sin tirar de fotos reales
  return aiImage(aiPrompt, seed, styleInfo);
}

async function getSlideImages(entity1, entity2, aiPrompt, mode, seed, styleInfo) {
  const [imgA, imgB] = await Promise.all([
    getOneImage(entity1, aiPrompt, mode, seed, styleInfo),
    getOneImage(entity2, aiPrompt + ", alternate angle", mode, seed + 500, styleInfo),
  ]);
  if (imgA && imgB && imgA === imgB) return [imgA, null];
  return [imgA, imgB];
}

function addGradientBar(slide, x, y, w, h, color) {
  const steps = 4;
  for (let k = 0; k < steps; k++) {
    slide.addShape("rect", {
      x: x + (w / steps) * k, y, w: w / steps, h,
      fill: { color, transparency: k * 20 }, line: { type: "none" },
    });
  }
}

function addCaptionGradient(slide, x, y, w, h, caption, accent) {
  const bandH = h * 0.28;
  const steps = 5;
  for (let k = 0; k < steps; k++) {
    slide.addShape("rect", {
      x, y: y + h - bandH + (bandH / steps) * k, w, h: bandH / steps,
      fill: { color: "000000", transparency: 85 - k * 14 }, line: { type: "none" },
    });
  }
  if (caption) {
    slide.addShape("rect", { x: x + 0.15, y: y + h - 0.5, w: 0.3, h: 0.03, fill: { color: accent }, line: { type: "none" } });
    slide.addText(caption, {
      x: x + 0.15, y: y + h - 0.45, w: w - 0.3, h: 0.35,
      fontFace: "Trebuchet MS", fontSize: 12, bold: true, color: "FFFFFF", align: "left", valign: "middle",
    });
  }
}

// Insignias/formas geométricas decorativas junto al título (triángulo + círculo + barra)
function addTitleBadge(slide, x, y, accent) {
  slide.addShape("ellipse", { x: x - 0.02, y: y + 0.34, w: 0.16, h: 0.16, fill: { color: accent }, line: { type: "none" } });
  slide.addShape("rect", { x: x - 0.02, y: y + 0.03, w: 0.06, h: 0.28, fill: { color: accent, transparency: 30 }, line: { type: "none" } });
}

async function buildPptx(outline, imageMode, paletteKey, styleInfo) {
  const palette = THEME_PALETTES[paletteKey] || THEME_PALETTES.dorado;
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";

  const coverImg = await getOneImage(outline.coverEntity, `${outline.title}, cinematic dramatic scene`, imageMode, 1, styleInfo);

  const cover = pres.addSlide();
  cover.background = { color: palette.coverBg };

  if (coverImg) {
    cover.addImage({ data: coverImg, x: 0, y: 0, w: 13.33, h: 7.5, sizing: { type: "cover", w: 13.33, h: 7.5 } });
    cover.addShape("rect", { x: 0, y: 0, w: 13.33, h: 7.5, fill: { color: palette.coverBg, transparency: 35 }, line: { type: "none" } });
    cover.addShape("rect", { x: 0, y: 3.7, w: 13.33, h: 3.8, fill: { color: "000000", transparency: 55 }, line: { type: "none" } });
  }

  // Formas geométricas decorativas de portada
  cover.addShape("ellipse", { x: 11.6, y: -1.4, w: 3.4, h: 3.4, fill: { color: palette.accent, transparency: 82 }, line: { type: "none" } });
  cover.addShape("rect", { x: -1.2, y: 5.4, w: 15.7, h: 0.5, fill: { color: palette.accent, transparency: 82 }, line: { type: "none" }, rotate: -4 });
  cover.addShape("rect", { x: -1, y: 5.6, w: 15.3, h: 0.06, fill: { color: palette.accent }, rotate: -4 });
  cover.addShape("rect", { x: -1, y: 5.85, w: 15.3, h: 0.02, fill: { color: palette.accentLight }, rotate: -4 });
  cover.addShape("triangle", { x: 12.5, y: 6.0, w: 0.6, h: 0.6, fill: { color: palette.accent, transparency: 60 }, line: { type: "none" }, rotate: 20 });

  addGradientBar(cover, 0.8, 1.75, 0.9, 0.06, palette.accent);

  cover.addText("PRESENTACIÓN", {
    x: 0.8, y: 2.0, w: 8, h: 0.4,
    fontFace: "Trebuchet MS", fontSize: 13, color: palette.accent, charSpacing: 3, bold: true,
  });
  cover.addText(outline.title || "Presentación", {
    x: 0.8, y: 2.4, w: 11.7, h: 1.6,
    fontFace: "Georgia", fontSize: 42, bold: true, color: "FFFFFF", align: "left",
    shadow: { type: "outer", color: "000000", opacity: 0.5, blur: 8, offset: 2, angle: 90 },
  });
  if (outline.subtitle) {
    cover.addText(outline.subtitle, {
      x: 0.8, y: 3.9, w: 11.7, h: 0.8,
      fontFace: "Cambria", italic: true, fontSize: 18, color: "D8D8D8", align: "left",
    });
  }

  const slideImages = await Promise.all(
    outline.slides.map((s, i) =>
      getSlideImages(s.imageEntity, s.imageEntity2, s.imagePrompt || s.title || outline.title, imageMode, (i + 1) * 10, styleInfo)
    )
  );

  for (let i = 0; i < outline.slides.length; i++) {
    const s = outline.slides[i];
    const theme = palette.themes[i % palette.themes.length];
    const slide = pres.addSlide();
    slide.background = { color: theme.bg };

    slide.addText(String(i + 1).padStart(2, "0"), {
      x: -0.3, y: -0.6, w: 4, h: 2.2,
      fontFace: "Impact", fontSize: 130, bold: true, color: theme.numTint, align: "left",
    });

    const imageOnRight = i % 2 === 0;
    const textX = imageOnRight ? 0.7 : 6.9;
    const imgX = imageOnRight ? 7.1 : 0.7;

    addTitleBadge(slide, textX - 0.28, 0.55, palette.accent);

    slide.addText(s.title || `Diapositiva ${i + 1}`, {
      x: textX, y: 0.55, w: 5.6, h: 0.9,
      fontFace: "Georgia", fontSize: 25, bold: true, color: theme.ink,
    });

    addGradientBar(slide, textX, 1.5, 2.0, 0.03, palette.accent);

    const bulletRuns = [];
    const rawBullets = s.bullets || [];
    rawBullets.forEach((b, bi) => {
      const isObj = typeof b === "object" && b !== null;
      const lead = isObj ? b.lead : String(b).split(" ").slice(0, 3).join(" ");
      const rest = isObj ? b.rest : String(b).split(" ").slice(3).join(" ");
      bulletRuns.push({
        text: lead,
        options: { bullet: { code: "25CF", color: palette.accent }, bold: true, color: theme.ink, fontFace: "Calibri", breakLine: false },
      });
      bulletRuns.push({
        text: rest ? ` ${rest}` : "",
        options: { italic: true, color: theme.muted, fontFace: "Calibri", breakLine: bi < rawBullets.length - 1, paraSpaceAfter: 10 },
      });
    });

    slide.addText(bulletRuns, {
      x: textX, y: 1.85, w: 5.6, h: 4.6, fontSize: 15, lineSpacingMultiple: 1.35, valign: "top",
    });

    const [mainImg, smallImg] = slideImages[i];
    const thumbW = 2.3, thumbH = 1.9;
    const thumbX = imageOnRight ? imgX - 0.15 : imgX + 5.5 - thumbW + 0.15;
    const thumbY = 6.6 - thumbH + 0.55;

    if (mainImg) {
      slide.addShape("rect", { x: imgX - 0.08, y: 0.52, w: 5.66, h: 6.16, fill: { color: palette.coverBg }, line: { type: "none" } });
      slide.addImage({
        data: mainImg, x: imgX, y: 0.6, w: 5.5, h: 6.0, sizing: { type: "cover", w: 5.5, h: 6.0 },
        shadow: { type: "outer", color: "000000", opacity: 0.4, blur: 14, offset: 5, angle: 90 },
      });
      addCaptionGradient(slide, imgX, 0.6, 5.5, 6.0, s.imageCaption || s.imageEntity, palette.accent);
      slide.addShape("rect", { x: imgX, y: 0.6, w: 5.5, h: 6.0, fill: { type: "none" }, line: { color: palette.accent, width: 2.5 } });
      // Marca geométrica en la esquina (triángulo pequeño)
      slide.addShape("triangle", { x: imgX + 5.5 - 0.45, y: 0.6, w: 0.45, h: 0.45, fill: { color: palette.accent }, line: { type: "none" }, rotate: 180 });
    } else {
      slide.addShape("rect", { x: imgX, y: 0.6, w: 5.5, h: 6.0, fill: { color: palette.coverBg }, line: { color: palette.accent, width: 2 } });
      slide.addText((s.title || outline.title || "?").charAt(0).toUpperCase(), {
        x: imgX, y: 2.6, w: 5.5, h: 2.0,
        fontFace: "Georgia", fontSize: 90, bold: true, color: palette.accent, align: "center", valign: "middle",
      });
    }

    if (smallImg) {
      slide.addShape("rect", {
        x: thumbX - 0.06, y: thumbY - 0.06, w: thumbW + 0.12, h: thumbH + 0.12,
        fill: { color: theme.bg === palette.coverBg ? palette.coverBg : "FFFFFF" }, line: { type: "none" },
        shadow: { type: "outer", color: "000000", opacity: 0.45, blur: 10, offset: 3, angle: 90 },
      });
      slide.addImage({ data: smallImg, x: thumbX, y: thumbY, w: thumbW, h: thumbH, sizing: { type: "cover", w: thumbW, h: thumbH } });
      slide.addShape("rect", { x: thumbX, y: thumbY, w: thumbW, h: thumbH, fill: { type: "none" }, line: { color: palette.accent, width: 2 } });
    }

    slide.addShape("roundRect", {
      x: 12.0, y: 6.85, w: 1.05, h: 0.55, rectRadius: 0.25,
      fill: { color: palette.accent, transparency: 80 }, line: { type: "none" },
    });
    slide.addShape("roundRect", {
      x: 12.15, y: 6.95, w: 0.75, h: 0.35, rectRadius: 0.18,
      fill: { color: theme.pillBg }, line: { type: "none" },
    });
    slide.addText(`${i + 1} / ${outline.slides.length}`, {
      x: 12.15, y: 6.95, w: 0.75, h: 0.35,
      fontFace: "Trebuchet MS", fontSize: 10, color: theme.pillText, align: "center", valign: "middle",
    });
  }

  const buffer = await pres.write({ outputType: "nodebuffer" });
  return buffer;
}

async function addTransitions(buffer, style) {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)\.xml/)[1], 10);
      const nb = parseInt(b.match(/slide(\d+)\.xml/)[1], 10);
      return na - nb;
    });

  const pool = TRANSITION_SETS[style] || TRANSITION_SETS.variado;
  const isRandom = style === "aleatorio";

  const tagFor = (kind) => {
    switch (kind) {
      case "fade": return `<p:transition spd="med"><p:fade/></p:transition>`;
      case "push": return `<p:transition spd="med"><p:push dir="l"/></p:transition>`;
      case "wipe": return `<p:transition spd="med"><p:wipe dir="l"/></p:transition>`;
      case "cover": return `<p:transition spd="med"><p:cover dir="l"/></p:transition>`;
      case "pull": return `<p:transition spd="med"><p:pull dir="l"/></p:transition>`;
      case "cut": return `<p:transition spd="med"><p:cut/></p:transition>`;
      case "circle": return `<p:transition spd="med"><p:circle/></p:transition>`;
      case "dissolve": return `<p:transition spd="med"><p:dissolve/></p:transition>`;
      case "newsflash": return `<p:transition spd="med"><p:newsflash/></p:transition>`;
      case "wheel": return `<p:transition spd="med"><p:wheel spokes="4"/></p:transition>`;
      case "blinds": return `<p:transition spd="med"><p:blinds dir="horz"/></p:transition>`;
      case "checker": return `<p:transition spd="med"><p:checker dir="horz"/></p:transition>`;
      case "comb": return `<p:transition spd="med"><p:comb dir="horz"/></p:transition>`;
      case "plus": return `<p:transition spd="med"><p:plus/></p:transition>`;
      case "wedge": return `<p:transition spd="med"><p:wedge/></p:transition>`;
      case "strips": return `<p:transition spd="med"><p:strips dir="ld"/></p:transition>`;
      case "diamond": return `<p:transition spd="med"><p:diamond/></p:transition>`;
      case "split": return `<p:transition spd="med"><p:split orient="horz" dir="out"/></p:transition>`;
      default: return `<p:transition spd="med"><p:fade/></p:transition>`;
    }
  };

  for (let idx = 0; idx < slideFiles.length; idx++) {
    const path = slideFiles[idx];
    let xml = await zip.file(path).async("string");
    if (xml.includes("<p:transition")) continue;

    const kind = isRandom ? pool[Math.floor(Math.random() * pool.length)] : pool[idx % pool.length];
    const transitionTag = tagFor(kind);

    if (xml.includes("<p:timing")) {
      xml = xml.replace("<p:timing", `${transitionTag}<p:timing`);
    } else {
      xml = xml.replace("</p:sld>", `${transitionTag}</p:sld>`);
    }
    zip.file(path, xml);
  }

  return zip.generateAsync({ type: "nodebuffer" });
}

export async function POST(req) {
  try {
    const { topic, count, imageMode, transitionStyle, theme, imageStyle } = await req.json();

    if (!topic || typeof topic !== "string" || !topic.trim()) {
      return Response.json({ error: "Falta el tema de la presentación." }, { status: 400 });
    }
    const n = Math.min(10, Math.max(3, Number(count) || 6));
    const mode = imageMode === "search" ? "search" : "ai";
    const style = TRANSITION_SETS[transitionStyle] ? transitionStyle : "variado";
    const paletteKey = THEME_PALETTES[theme] ? theme : "dorado";
    const styleInfo = IMAGE_STYLES[imageStyle] || IMAGE_STYLES.comic;

    const outline = await generateOutline(topic.trim(), n, styleInfo, mode);
    const rawBuffer = await buildPptx(outline, mode, paletteKey, styleInfo);
    const finalBuffer = await addTransitions(rawBuffer, style);

    return new Response(finalBuffer, {
      status: 200,
      headers: {
        "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "Content-Disposition": `attachment; filename="presentacion.pptx"`,
      },
    });
  } catch (err) {
    console.error(err);
    return Response.json({ error: err?.message || "Error generando la presentación." }, { status: 500 });
  }
}
