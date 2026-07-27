import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";

export const runtime = "nodejs";
export const maxDuration = 60;

const PALETTE = {
  navy: "1B2430",
  ink: "1A1A1A",
  paper: "FFFFFF",
  gold: "C9A227",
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
      "imagePrompt": "descripción visual en inglés, concreta, para buscar o generar una imagen relacionada"
    }
  ]
}

Reglas:
- Cada "bullets" debe tener entre 3 y 5 puntos, cada uno de máximo 12 palabras.
- "imagePrompt" siempre en inglés, describiendo una escena o imagen real, no un texto ni un diagrama.
- No repitas el mismo imagePrompt entre diapositivas.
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
        // Si el modelo está sobrecargado (503) o hay rate limit (429), reintenta con backoff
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

async function fetchAsBase64(url) {
  const res = await fetch(url);
  if (!res.ok) return null;
  const buf = Buffer.from(await res.arrayBuffer());
  const contentType = res.headers.get("content-type") || "image/jpeg";
  return `data:${contentType};base64,${buf.toString("base64")}`;
}

async function aiImage(prompt, seed) {
  const url = `https://image.pollinations.ai/prompt/${encodeURIComponent(
    prompt
  )}?width=1280&height=960&nologo=true&seed=${seed}`;
  return fetchAsBase64(url);
}

async function searchImage(prompt) {
  try {
    const searchUrl = `https://commons.wikimedia.org/w/api.php?action=query&generator=search&gsrsearch=${encodeURIComponent(
      "filetype:bitmap " + prompt
    )}&gsrnamespace=6&gsrlimit=1&prop=imageinfo&iiprop=url&iiurlwidth=1280&format=json&origin=*`;
    const res = await fetch(searchUrl);
    if (!res.ok) return null;
    const data = await res.json();
    const pages = data?.query?.pages;
    if (!pages) return null;
    const first = Object.values(pages)[0];
    const imgUrl = first?.imageinfo?.[0]?.thumburl || first?.imageinfo?.[0]?.url;
    if (!imgUrl) return null;
    return fetchAsBase64(imgUrl);
  } catch {
    return null;
  }
}

async function getImage(prompt, mode, seed) {
  if (mode === "search") {
    const found = await searchImage(prompt);
    if (found) return found;
  }
  return aiImage(prompt, seed);
}

async function buildPptx(outline, imageMode) {
  const pres = new PptxGenJS();
  pres.layout = "LAYOUT_WIDE";

  const cover = pres.addSlide();
  cover.background = { color: PALETTE.navy };
  cover.addText(outline.title || "Presentación", {
    x: 0.8,
    y: 2.7,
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
      y: 4.05,
      w: 11.7,
      h: 0.8,
      fontFace: "Arial",
      fontSize: 18,
      color: PALETTE.gold,
      align: "left",
    });
  }

  // Descarga TODAS las imágenes en paralelo antes de armar las diapositivas
  const images = await Promise.all(
    outline.slides.map((s, i) =>
      getImage(s.imagePrompt || s.title || outline.title, imageMode, i + 1).catch(() => null)
    )
  );

  for (let i = 0; i < outline.slides.length; i++) {
    const s = outline.slides[i];
    const slide = pres.addSlide();
    slide.background = { color: PALETTE.paper };

    const imageOnRight = i % 2 === 0;
    const textX = imageOnRight ? 0.7 : 6.9;
    const imgX = imageOnRight ? 7.1 : 0.7;

    slide.addText(s.title || `Diapositiva ${i + 1}`, {
      x: textX,
      y: 0.6,
      w: 5.6,
      h: 1.0,
      fontFace: "Georgia",
      fontSize: 26,
      bold: true,
      color: PALETTE.ink,
    });

    const bullets = (s.bullets || []).map((b) => ({
      text: b,
      options: { bullet: { code: "2022" }, breakLine: true },
    }));
    if (bullets.length) bullets[bullets.length - 1].options.breakLine = false;

    slide.addText(bullets, {
      x: textX,
      y: 1.8,
      w: 5.6,
      h: 4.8,
      fontFace: "Arial",
      fontSize: 15,
      color: PALETTE.muted,
      lineSpacingMultiple: 1.3,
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
    }

    slide.addText(`${i + 1} / ${outline.slides.length}`, {
      x: 12.4,
      y: 7.05,
      w: 0.8,
      h: 0.35,
      fontFace: "Arial",
      fontSize: 10,
      color: PALETTE.muted,
      align: "right",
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
      
