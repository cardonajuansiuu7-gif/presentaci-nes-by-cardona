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
- "imagePrompt" s
