"use client";

import { useState } from "react";

export default function Home() {
  const [topic, setTopic] = useState("");
  const [count, setCount] = useState(6);
  const [imageMode, setImageMode] = useState("ai");
  const [transitionStyle, setTransitionStyle] = useState("variado");
  const [theme, setTheme] = useState("dorado");
  const [imageStyle, setImageStyle] = useState("comic");
  const [loading, setLoading] = useState(false);
  const [status, setStatus] = useState(null);
  const [error, setError] = useState(false);

  const cards = Math.min(6, Math.max(3, Math.round(count / 2)));

  async function handleSubmit(e) {
    e.preventDefault();
    if (!topic.trim()) return;
    setLoading(true);
    setError(false);
    setStatus("Generando el guion de la presentación con IA…");

    try {
      const res = await fetch("/api/generate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ topic, count, imageMode, transitionStyle, theme, imageStyle }),
      });

      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data.error || "Algo falló generando la presentación.");
      }

      setStatus("Armando el archivo .pptx…");
      const blob = await res.blob();
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${topic.trim().slice(0, 40).replace(/[^\w\s-]/g, "") || "presentacion"}.pptx`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setStatus("Listo. Tu presentación se descargó — ábrela desde tus Descargas.");
    } catch (err) {
      setError(true);
      setStatus(err.message || "Ocurrió un error inesperado.");
    } finally {
      setLoading(false);
    }
  }

  return (
    <main className="page">
      <div className="shell">
        <p className="eyebrow">Diapos</p>
        <h1>
          Tu presentación, <em>hecha por IA</em>
        </h1>
        <p className="sub">
          Escribe el tema, elige cuántas diapositivas quieres, y Diapos escribe el
          contenido, busca o genera las imágenes, y arma el PowerPoint completo.
        </p>

        <div className="deck-preview">
          {Array.from({ length: cards }).map((_, i) => (
            <div
              key={i}
              className="deck-card"
              style={{
                transform: `translate(${i * 10}px, ${i * 6}px) rotate(${
                  (i - cards / 2) * 2.5
                }deg)`,
                zIndex: cards - i,
              }}
            />
          ))}
        </div>

        <form onSubmit={handleSubmit}>
          <div>
            <label htmlFor="topic">Tema de la presentación</label>
            <input
              id="topic"
              type="text"
              placeholder="Ej: La historia del café en Colombia"
              value={topic}
              onChange={(e) => setTopic(e.target.value)}
              required
            />
          </div>

          <div className="row">
            <div>
              <label htmlFor="count">Número de diapositivas</label>
              <select
                id="count"
                value={count}
                onChange={(e) => setCount(Number(e.target.value))}
              >
                {[4, 5, 6, 7, 8, 9, 10].map((n) => (
                  <option key={n} value={n}>
                    {n} diapositivas
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div>
            <label>Imágenes</label>
            <div className="imgmode">
              <button
                type="button"
                className={imageMode === "ai" ? "active" : ""}
                onClick={() => setImageMode("ai")}
              >
                Generadas con IA
              </button>
              <button
                type="button"
                className={imageMode === "search" ? "active" : ""}
                onClick={() => setImageMode("search")}
              >
                Buscadas en la web
              </button>
            </div>
          </div>

          <div>
            <label>Tema visual</label>
            <div className="imgmode" style={{ flexWrap: "wrap" }}>
              <button type="button" className={theme === "dorado" ? "active" : ""} onClick={() => setTheme("dorado")}>
                Dorado clásico
              </button>
              <button type="button" className={theme === "editorial" ? "active" : ""} onClick={() => setTheme("editorial")}>
                Editorial azul
              </button>
              <button type="button" className={theme === "minimal" ? "active" : ""} onClick={() => setTheme("minimal")}>
                Minimal
              </button>
              <button type="button" className={theme === "vibrante" ? "active" : ""} onClick={() => setTheme("vibrante")}>
                Vibrante
              </button>
            </div>
          </div>

          {imageMode === "ai" && (
            <div className="style-reveal">
              <style jsx>{`
                .style-reveal {
                  animation: revealDown 0.25s ease-out;
                  overflow: hidden;
                }
                @keyframes revealDown {
                  from { opacity: 0; max-height: 0; transform: translateY(-6px); }
                  to { opacity: 1; max-height: 200px; transform: translateY(0); }
                }
              `}</style>
              <label>Estilo de las imágenes IA</label>
              <div className="imgmode" style={{ flexWrap: "wrap" }}>
                <button type="button" className={imageStyle === "realista" ? "active" : ""} onClick={() => setImageStyle("realista")}>
                  Realista
                </button>
                <button type="button" className={imageStyle === "animado" ? "active" : ""} onClick={() => setImageStyle("animado")}>
                  Animado
                </button>
                <button type="button" className={imageStyle === "comic" ? "active" : ""} onClick={() => setImageStyle("comic")}>
                  Cómic
                </button>
                <button type="button" className={imageStyle === "digital" ? "active" : ""} onClick={() => setImageStyle("digital")}>
                  Arte digital
                </button>
              </div>
            </div>
          )}

          <div>
            <label>Estilo de transiciones</label>
            <div className="imgmode" style={{ flexWrap: "wrap" }}>
              <button
                type="button"
                className={transitionStyle === "suave" ? "active" : ""}
                onClick={() => setTransitionStyle("suave")}
              >
                Suave
              </button>
              <button
                type="button"
                className={transitionStyle === "dinamico" ? "active" : ""}
                onClick={() => setTransitionStyle("dinamico")}
              >
                Dinámico
              </button>
              <button
                type="button"
                className={transitionStyle === "variado" ? "active" : ""}
                onClick={() => setTransitionStyle("variado")}
              >
                Variado
              </button>
              <button
                type="button"
                className={transitionStyle === "aleatorio" ? "active" : ""}
                onClick={() => setTransitionStyle("aleatorio")}
              >
                Aleatorio
              </button>
            </div>
          </div>

          <button className="submit" type="submit" disabled={loading}>
            {loading ? "Creando…" : "Crear presentación"}
          </button>
        </form>

        {status && (
          <div className={`status ${error ? "error" : ""}`}>{status}</div>
        )}

        <p className="footer-note">
          La generación puede tardar entre 30 segundos y 2 minutos según el número
          de diapositivas e imágenes.
        </p>
      </div>
    </main>
  );
    }
