import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";

export const runtime = "nodejs";
export const maxDuration = 60;

const PALETTE = {
  navy: "1B2430",
  ink: "1A1A1A",
  paper: "FFFFFF",
  cream: "F7F3EA",
  gold: "C9A227",
  goldLight: "E8D48A",
  muted: "6B7280",
};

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
  "slides": [
    {
      "title": "Título de la diapositiva (corto)",
      "bullets": ["punto 1 breve", "punto 2 breve", "punto 3 breve"],
      "imagePrompt": "descripción visual en inglés, concreta, para buscar o generar una imagen relacionada",
      "imageSearchTerm": "2-4 palabras clave en inglés, muy específicas, para buscar una foto real (nombres propios, lugares, eventos)"
    }
  ]
}

Reglas:
- Cada "bullets" debe tener entre 3 y 5 puntos, cada uno de máximo 12 palabras.
- "imagePrompt" siempre en inglés, describiendo una escena o imagen real, no un texto ni un diagrama.
- "imageSearchTerm" debe ser un término de búsqueda corto y muy específico (ej. nombres de personas, equipos, lugares reales) para encontrar una foto real relacionada.
- No repitas el mismo imagePrompt ni el mismo imageSearchTerm entre diapositivas.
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

async function fetchAsBase64(url, ms) {
  try {
    const res = await fetchWithTimeout(
      url,
      { headers: { "User-Agent": "Mozilla/5.0 (compatible; SlideBot/1.0)" } },
      ms
    );
    if (!res.ok) return null;
    const buf = Buffer.from(await res.arrayBuffer());
    if (buf.length < 500) return null; // respuesta vacía o de error disfrazada de imagen
    const contentType = res.headers.get("content-type") || "image/jpeg";
    return `data:${contentType};base64,${buf.toString("base64")}`;
  } catch {
    return null;
  }
}

async function aiImage(prompt, seed) {
  const url = `https://image.pollinations.ai/prompt/${encodeURIComponent(
    prompt
  )}?width=1280&height=960&nologo=true&seed=${seed}`;
  // Dos intentos: si el primero falla o tarda demasiado, probamos con otra seed.
  let img = await fetchAsBase64(url, 18000);
  if (!img) {
    const retryUrl = `https://image.pollinations.ai/prompt/${encodeURIComponent(
      prompt
    )}?width=1280&height=960&nologo=true&seed=${seed + 1000}`;
    img = await fetchAsBase64(retryUrl, 18000);
  }
  return img;
}

async function searchImage(term) {
  try {
    const searchUrl = `https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrsearch=${encodeURIComponent(
      "filetype:bitmap " + term
    )}&gsrnamespace=6&gsrlimit=3&prop=imageinfo&iiprop=url&iiurlwidth=1280&format=json&origin=*`;
    const res = await fetchWithTimeout(searchUrl, {}, 10000);
    if (!res.ok) return null;
    const data = await res.json();
    const pages = data?.query?.pages;
    if (!pages) return null;
    const candidates = Object.values(pages);
    for (const p of candidates) {
      const imgUrl = p?.imageinfo?.[0]?.thumburl || p?.imageinfo?.[0]?.url;
      if (!imgUrl) continue;
      const b64 = await fetchAsBase64(imgUrl, 12000);
      if (b64) return b64;
    }
    return null;
  } catch {
    return null;
  }
}

// Siempre prioriza una foto real (se ve mucho mejor que la IA generativa gratuita).
// Si no encuentra nada real, recién ahí genera con IA. El modo "search" solo
// desactiva del todo el respaldo de IA.
async function getImage(searchTerm, aiPrompt, mode, seed) {
  const real = await searchImage(searchTerm || aiPrompt);
  if (real) return real;
  if (mode === "search") return null;
  return aiImage(aiPrompt, seed);
}

async function buildPptx(outline, imageMode) {
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";

  // ---------- PORTADA ----------
  const cover = pres.addSlide();
  cover.background = { color: PALETTE.navy };

  cover.addShape("rect", {
    x: -1, y: 5.6, w: 15.3, h: 0.06, fill: { color: PALETTE.gold }, rotate: -4,
  });
  cover.addShape("rect", {
    x: -1, y: 5.85, w: 15.3, h: 0.02, fill: { color: PALETTE.goldLight }, rotate: -4,
  });
  cover.addShape("ellipse", {
    x: 11.6, y: -1.2, w: 3.2, h: 3.2, fill: { color: "24344A" }, line: { type: "none" },
  });
  cover.addShape("ellipse", {
    x: 12.6, y: -0.4, w: 1.6, h: 1.6, fill: { color: PALETTE.gold }, line: { type: "none" }, fill_opacity: 15,
  });

  cover.addText("PRESENTACIÓN", {
    x: 0.8, y: 2.15, w: 8, h: 0.4,
    fontFace: "Arial", fontSize: 13, color: PALETTE.gold,
    charSpacing: 3, bold: true,
  });
  cover.addText(outline.title || "Presentación", {
    x: 0.8,
    y: 2.55,
    w: 11.7,
    h: 1.6,
    fontFace: "Georgia",
    fontSize: 40,
    bold: true,
    color: PALETTE.paper,
    align: "left",
  });
  if (outline.subtitle) {
    cover.addText(outline.subtitle, {
      x: 0.8,
      y: 4.0,
      w: 11.7,
      h: 0.8,
      fontFace: "Arial",
      fontSize: 18,
      color: "C9C9C9",
      align: "left",
    });
  }

  // Descarga TODAS las imágenes en paralelo antes de armar las diapositivas
  const images = await Promise.all(
    outline.slides.map((s, i) =>
      getImage(s.imageSearchTerm, s.imagePrompt || s.title || outline.title, imageMode, i + 1)
    )
  );

  for (let i = 0; i < outline.slides.length; i++) {
    const s = outline.slides[i];
    const slide = pres.addSlide();
    slide.background = { color: i % 2 === 0 ? PALETTE.paper : PALETTE.cream };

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

    const imgData = images[i];

    if (imgData) {
      slide.addImage({
        data: imgData,
        x: imgX,
        y: 0.6,
        w: 5.5,
        h: 6.0,
        sizing: { type: "cover", w: 5.5, h: 6.0 },
        shadow: {
          type: "outer",
          color: "000000",
          opacity: 0.35,
          blur: 12,
          offset: 4,
          angle: 90,
        },
      });
      slide.addShape("rect", {
        x: imgX, y: 0.6, w: 5.5, h: 6.0,
        fill: { type: "none" },
        line: { color: PALETTE.gold, width: 2 },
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

async function addFadeTransitions(buffer) {
  const zip = await JSZip.loadAsync(buffer);
  const slideFiles = Object.keys(zip.files).filter((f) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(f)
  );

  for (const path of slideFiles) {
    let xml = await zip.file(path).async("string");
    if (xml.includes("<p:transition")) continue;

    const transitionTag = `<p:transition spd="med"><p:fade/></p:transition>`;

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
    const finalBuffer = await addFadeTransitions(rawBuffer);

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
