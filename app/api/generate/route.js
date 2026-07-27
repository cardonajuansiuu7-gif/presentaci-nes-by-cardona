import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";

export const runtime = "nodejs";
export const maxDuration = 60;

const PALETTE = {
  navy: "1B2430",
  navy2: "24344A",
  ink: "1A1A1A",
  paper: "FFFFFF",
  cream: "F7F3EA",
  gold: "C9A227",
  goldLight: "E8D48A",
  muted: "6B7280",
};

const TRANSITIONS = ["fade", "push", "wipe", "cover"];

async function generateOutline(topic, count) {
  const key = process.env.GEMINI_API_KEY;
  if (!key) {
    throw new Error(
      "Falta configurar GEMINI_API_KEY en las variables de entorno del proyecto."
    );
  }

  const prompt = `Eres un experto diseñador de presentaciones. Crea el contenido para una presentación de PowerPoint sobre: "${topic}".

Genera exactamente ${count} diapositivas de contenido (sin contar la portada).
Responde SOLO con un JSON válido, sin texto adicional, con esta forma exacta:

{
  "title": "Título principal corto y llamativo",
  "subtitle": "Subtítulo de una línea",
  "coverEntity": "el nombre en inglés de UNA entidad conocida que represente bien el tema general (persona, equipo, país o evento), para usar como foto de fondo de la portada",
  "slides": [
    {
      "title": "Título de la diapositiva (corto)",
      "bullets": ["punto 1 breve", "punto 2 breve", "punto 3 breve"],
      "imagePrompt": "descripción visual en inglés, concreta y realista, para generar una imagen fotorrealista relacionada",
      "imageEntity": "nombre en inglés de UNA entidad conocida principal para esta diapositiva (persona, equipo, selección, estadio o país). Solo el nombre propio, nunca una frase.",
      "imageEntity2": "nombre en inglés de UNA SEGUNDA entidad conocida distinta y relacionada con esta diapositiva (otro jugador, el equipo rival, el estadio, etc.), para una segunda foto. Solo el nombre propio."
    }
  ]
}

Reglas:
- Cada "bullets" debe tener entre 3 y 5 puntos, cada uno de máximo 12 palabras.
- "imagePrompt" siempre en inglés, describiendo una escena o imagen real, no un texto ni un diagrama.
- "imageEntity" e "imageEntity2" deben ser SOLO nombres propios conocidos, nunca frases descriptivas, y deben ser distintos entre sí.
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
            generationConfig: {
              temperature: 0.9,
              responseMimeType: "application/json",
            },
          }),
        }
      );

      if (!res.ok) {
        const errText = await res.text().catch(() => "");
        if ((res.status === 503 || res.status === 429) && attempt < maxRetries) {
          lastError = new Error(
            `La IA de contenido (Gemini) respondió con error ${res.status}. ${errText.slice(
              0,
              200
            )}`
          );
          await new Promise((r) => setTimeout(r, attempt * 1500));
          continue;
        }
        throw new Error(
          `La IA de contenido (Gemini) respondió con error ${res.status}. ${errText.slice(
            0,
            200
          )}`
        );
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
  return fetch(url, { ...options, signal: controller.signal }).finally(() =>
    clearTimeout(id)
  );
}

const WIKI_UA =
  "SlideDeckBot/1.0 (presentaciones automaticas; contacto: no-reply@vercel.app)";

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

// Imagen fotorrealista de alta calidad usando el modelo "flux" de Pollinations
// (gratis, y mucho mejor que el modelo por defecto "turbo").
async function aiImage(prompt, seed) {
  const build = (s) =>
    `https://image.pollinations.ai/prompt/${encodeURIComponent(
      prompt
    )}?width=1280&height=960&nologo=true&model=flux&seed=${s}&enhance=true`;

  let img = await fetchAsBase64(build(seed), 25000);
  if (!img) img = await fetchAsBase64(build(seed + 1000), 25000);
  return img;
}

// Foto principal de una entidad conocida vía Wikipedia (más confiable que
// buscar frases sueltas).
async function wikipediaPageImage(entity) {
  try {
    const searchUrl = `https://en.wikipedia.org/w/api.php?action=query&list=search&srsearch=${encodeURIComponent(
      entity
    )}&srlimit=1&format=json&origin=*`;
    const searchRes = await fetchWithTimeout(
      searchUrl,
      { headers: { "User-Agent": WIKI_UA } },
      10000
    );
    if (!searchRes.ok) return null;
    const searchData = await searchRes.json();
    const pageTitle = searchData?.query?.search?.[0]?.title;
    if (!pageTitle) return null;

    const imgUrl = `https://en.wikipedia.org/w/api.php?action=query&titles=${encodeURIComponent(
      pageTitle
    )}&prop=pageimages&pithumbsize=1280&format=json&origin=*`;
    const imgRes = await fetchWithTimeout(
      imgUrl,
      { headers: { "User-Agent": WIKI_UA } },
      10000
    );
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
    const searchUrl = `https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrsearch=${encodeURIComponent(
      term
    )}&gsrnamespace=6&gsrlimit=5&prop=imageinfo&iiprop=url&iiurlwidth=1280&format=json&origin=*`;
    const res = await fetchWithTimeout(
      searchUrl,
      { headers: { "User-Agent": WIKI_UA } },
      10000
    );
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

// Orden de intentos para UNA foto: (1) Wikipedia por entidad, (2) Commons por
// entidad, (3) generada con IA (flux) si se permite.
async function getOneImage(entity, aiPrompt, mode, seed) {
  if (entity) {
    const wiki = await wikipediaPageImage(entity);
    if (wiki) return wiki;
    const commons = await commonsSearch(entity);
    if (commons) return commons;
  }
  if (mode === "search") return null;
  return aiImage(aiPrompt, seed);
}

// Devuelve hasta 2 imágenes reales/generadas distintas para una diapositiva.
async function getSlideImages(entity1, entity2, aiPrompt, mode, seed) {
  const [imgA, imgB] = await Promise.all([
    getOneImage(entity1, aiPrompt, mode, seed),
    getOneImage(entity2, aiPrompt + ", alternate angle", mode, seed + 500),
  ]);
  // Evita usar la misma imagen duplicada si ambas cayeron al mismo respaldo de IA
  if (imgA && imgB && imgA === imgB) return [imgA, null];
  return [imgA, imgB];
}

async function buildPptx(outline, imageMode) {
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";

  // ---------- PORTADA ----------
  const coverImg = await getOneImage(
    outline.coverEntity,
    `${outline.title}, cinematic photo`,
    imageMode,
    1
  );

  const cover = pres.addSlide();
  cover.background = { color: PALETTE.navy };

  if (coverImg) {
    cover.addImage({
      data: coverImg,
      x: 0, y: 0, w: 13.33, h: 7.5,
      sizing: { type: "cover", w: 13.33, h: 7.5 },
    });
    // Capa oscura para legibilidad del texto
    cover.addShape("rect", {
      x: 0, y: 0, w: 13.33, h: 7.5,
      fill: { color: PALETTE.navy, transparency: 35 },
      line: { type: "none" },
    });
    cover.addShape("rect", {
      x: 0, y: 3.7, w: 13.33, h: 3.8,
      fill: { color: "000000", transparency: 55 },
      line: { type: "none" },
    });
  }

  cover.addShape("rect", {
    x: -1, y: 5.6, w: 15.3, h: 0.06, fill: { color: PALETTE.gold }, rotate: -4,
  });
  cover.addShape("rect", {
    x: -1, y: 5.85, w: 15.3, h: 0.02, fill: { color: PALETTE.goldLight }, rotate: -4,
  });
  cover.addShape("rect", {
    x: 0.8, y: 1.75, w: 0.9, h: 0.06, fill: { color: PALETTE.gold }, line: { type: "none" },
  });

  cover.addText("PRESENTACIÓN", {
    x: 0.8, y: 2.0, w: 8, h: 0.4,
    fontFace: "Arial", fontSize: 13, color: PALETTE.gold,
    charSpacing: 3, bold: true,
  });
  cover.addText(outline.title || "Presentación", {
    x: 0.8,
    y: 2.4,
    w: 11.7,
    h: 1.6,
    fontFace: "Georgia",
    fontSize: 42,
    bold: true,
    color: PALETTE.paper,
    align: "left",
  });
  if (outline.subtitle) {
    cover.addText(outline.subtitle, {
      x: 0.8,
      y: 3.9,
      w: 11.7,
      h: 0.8,
      fontFace: "Arial",
      fontSize: 18,
      color: "C9C9C9",
      align: "left",
    });
  }

  // Imágenes de todas las diapositivas de contenido, en paralelo
  const slideImages = await Promise.all(
    outline.slides.map((s, i) =>
      getSlideImages(
        s.imageEntity,
        s.imageEntity2,
        s.imagePrompt || s.title || outline.title,
        imageMode,
        (i + 1) * 10
      )
    )
  );

  for (let i = 0; i < outline.slides.length; i++) {
    const s = outline.slides[i];
    const slide = pres.addSlide();
    slide.background = { color: i % 2 === 0 ? PALETTE.paper : PALETTE.cream };

    slide.addText(String(i + 1).padStart(2, "0"), {
      x: -0.3, y: -0.6, w: 4, h: 2.2,
      fontFace: "Georgia", fontSize: 130, bold: true,
      color: i % 2 === 0 ? "F0EDE6" : "EFE7D2",
      align: "left",
    });

    const imageOnRight = i % 2 === 0;
    const textX = imageOnRight ? 0.7 : 6.9;
    const imgX = imageOnRight ? 7.1 : 0.7;

    slide.addShape("rect", {
      x: textX - 0.25, y: 0.62, w: 0.06, h: 0.62,
      fill: { color: PALETTE.gold }, line: { type: "none" },
    });

    slide.addText(s.title || `Diapositiva ${i + 1}`, {
      x: textX,
      y: 0.55,
      w: 5.6,
      h: 0.9,
      fontFace: "Georgia",
      fontSize: 25,
      bold: true,
      color: PALETTE.ink,
    });

    slide.addShape("rect", {
      x: textX, y: 1.5, w: 2.0, h: 0.02,
      fill: { color: PALETTE.gold }, line: { type: "none" },
    });

    const bullets = (s.bullets || []).map((b) => ({
      text: b,
      options: {
        bullet: { code: "25CF", color: PALETTE.gold },
        breakLine: true,
        paraSpaceAfter: 10,
      },
    }));
    if (bullets.length) bullets[bullets.length - 1].options.breakLine = false;

    slide.addText(bullets, {
      x: textX,
      y: 1.85,
      w: 5.6,
      h: 4.6,
      fontFace: "Arial",
      fontSize: 15,
      color: PALETTE.muted,
      lineSpacingMultiple: 1.35,
      valign: "top",
    });

    const [mainImg, smallImg] = slideImages[i];
    const mainCornerX = imageOnRight ? imgX : imgX; // esquina para la miniatura, lado opuesto al texto
    const thumbW = 2.3, thumbH = 1.9;
    const thumbX = imageOnRight ? imgX - 0.15 : imgX + 5.5 - thumbW + 0.15;
    const thumbY = 6.6 - thumbH + 0.55;

    if (mainImg) {
      slide.addShape("rect", {
        x: imgX - 0.08, y: 0.52, w: 5.66, h: 6.16,
        fill: { color: PALETTE.navy }, line: { type: "none" },
      });
      slide.addImage({
        data: mainImg,
        x: imgX,
        y: 0.6,
        w: 5.5,
        h: 6.0,
        sizing: { type: "cover", w: 5.5, h: 6.0 },
        shadow: {
          type: "outer", color: "000000", opacity: 0.4, blur: 14, offset: 5, angle: 90,
        },
      });
      slide.addShape("rect", {
        x: imgX, y: 0.6, w: 5.5, h: 6.0,
        fill: { type: "none" }, line: { color: PALETTE.gold, width: 2.5 },
      });
    } else {
      slide.addShape("rect", {
        x: imgX, y: 0.6, w: 5.5, h: 6.0,
        fill: { color: PALETTE.navy }, line: { color: PALETTE.gold, width: 2 },
      });
      slide.addText((s.title || outline.title || "?").charAt(0).toUpperCase(), {
        x: imgX, y: 2.6, w: 5.5, h: 2.0,
        fontFace: "Georgia", fontSize: 90, bold: true,
        color: PALETTE.gold, align: "center", valign: "middle",
      });
    }

    // Segunda foto pequeña tipo "collage", superpuesta en una esquina
    if (smallImg) {
      slide.addShape("rect", {
        x: thumbX - 0.06, y: thumbY - 0.06, w: thumbW + 0.12, h: thumbH + 0.12,
        fill: { color: PALETTE.paper }, line: { type: "none" },
        shadow: { type: "outer", color: "000000", opacity: 0.45, blur: 10, offset: 3, angle: 90 },
      });
      slide.addImage({
        data: smallImg,
        x: thumbX, y: thumbY, w: thumbW, h: thumbH,
        sizing: { type: "cover", w: thumbW, h: thumbH },
      });
      slide.addShape("rect", {
        x: thumbX, y: thumbY, w: thumbW, h: thumbH,
        fill: { type: "none" }, line: { color: PALETTE.gold, width: 2 },
      });
    }

    slide.addShape("roundRect", {
      x: 12.15, y: 6.95, w: 0.75, h: 0.35, rectRadius: 0.18,
      fill: { color: PALETTE.navy }, line: { type: "none" },
    });
    slide.addText(`${i + 1} / ${outline.slides.length}`, {
      x: 12.15,
      y: 6.95,
      w: 0.75,
      h: 0.35,
      fontFace: "Arial",
      fontSize: 10,
      color: PALETTE.paper,
      align: "center",
      valign: "middle",
    });
  }

  const buffer = await pres.write({ outputType: "nodebuffer" });
  return buffer;
}

async function addTransitions(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files)
    .filter((f) => /^ppt\/slides\/slide\d+\.xml$/.test(f))
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)\.xml/)[1], 10);
      const nb = parseInt(b.match(/slide(\d+)\.xml/)[1], 10);
      return na - nb;
    });

  for (let idx = 0; idx < slideFiles.length; idx++) {
    const path = slideFiles[idx];
    let xml = await zip.file(path).async("string");
    if (xml.includes("<p:transition")) continue;

    const kind = TRANSITIONS[idx % TRANSITIONS.length];
    let transitionTag;
    if (kind === "fade") {
      transitionTag = `<p:transition spd="med"><p:fade/></p:transition>`;
    } else if (kind === "push") {
      transitionTag = `<p:transition spd="med"><p:push dir="l"/></p:transition>`;
    } else if (kind === "wipe") {
      transitionTag = `<p:transition spd="med"><p:wipe dir="l"/></p:transition>`;
    } else {
      transitionTag = `<p:transition spd="med"><p:cover dir="l"/></p:transition>`;
    }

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
    const { topic, count, imageMode } = await req.json();

    if (!topic || typeof topic !== "string" || !topic.trim()) {
      return Response.json({ error: "Falta el tema de la presentación." }, { status: 400 });
    }
    const n = Math.min(10, Math.max(3, Number(count) || 6));
    const mode = imageMode === "search" ? "search" : "ai";

    const outline = await generateOutline(topic.trim(), n);
    const rawBuffer = await buildPptx(outline, mode);
    const finalBuffer = await addTransitions(rawBuffer);

    return new Response(finalBuffer, {
      status: 200,
      headers: {
        "Content-Type":
          "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        "Content-Disposition": `attachment; filename="presentacion.pptx"`,
      },
    });
  } catch (err) {
    console.error(err);
    return Response.json(
      { error: err?.message || "Error generando la presentación." },
      { status: 500 }
    );
  }
}
