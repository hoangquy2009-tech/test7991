import express from "express";
import path from "path";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI } from "@google/genai";

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: "50mb" }));

  // API route for generating content via Gemini AI
  app.post("/api/generate", async (req, res) => {
    try {
      const apiKey = process.env.GEMINI_API_KEY;
      if (!apiKey) {
        return res.status(500).json({ error: "Chưa cấu hình GEMINI_API_KEY trong hệ thống." });
      }

      const ai = new GoogleGenAI({ apiKey });
      const { model = "gemini-3.6-flash", contents } = req.body;

      // Fallback chain in case of temporary 503 high demand or model rate limits
      const primaryModel = model || "gemini-3.6-flash";
      const fallbackModels = [
        primaryModel,
        "gemini-3.6-flash",
        "gemini-3.1-pro-preview",
        "gemini-flash-latest"
      ];
      const uniqueModels = Array.from(new Set(fallbackModels));

      let lastError: any = null;

      for (const targetModel of uniqueModels) {
        let attempts = 0;
        const maxAttempts = 3;

        while (attempts < maxAttempts) {
          try {
            console.log(`[API /generate] Requesting model: ${targetModel} (Attempt ${attempts + 1}/${maxAttempts})`);
            const response = await ai.models.generateContent({
              model: targetModel,
              contents,
            });

            if (response && response.text) {
              return res.json({ text: response.text });
            }
          } catch (err: any) {
            lastError = err;
            const errStr = String(err?.message || err);
            console.warn(`[API /generate] Error with ${targetModel} (Attempt ${attempts + 1}):`, errStr);

            const isTransient =
              errStr.includes("503") ||
              errStr.includes("UNAVAILABLE") ||
              errStr.includes("high demand") ||
              errStr.includes("RESOURCE_EXHAUSTED") ||
              errStr.includes("429") ||
              errStr.includes("Overloaded");

            if (isTransient && attempts < maxAttempts - 1) {
              attempts++;
              const delay = Math.pow(2, attempts) * 1000; // 2s, 4s
              console.log(`[API /generate] Waiting ${delay}ms before retrying ${targetModel}...`);
              await new Promise((resolve) => setTimeout(resolve, delay));
            } else {
              // Switch to next model in uniqueModels loop
              break;
            }
          }
        }
      }

      // If all models and retries failed
      const rawErrMsg = lastError?.message || "Hệ thống Google AI đang tạm thời quá tải.";
      return res.status(503).json({
        error: `Máy chủ Google AI hiện đang quá tải (503 Service Unavailable). Hệ thống đã tự động thử lại 3 lần nhưng chưa thành công. Vui lòng bấm "Tạo đề thi" lại lần nữa sau giây lát.\nChi tiết: ${rawErrMsg}`,
      });
    } catch (error: any) {
      console.error("Error generating content in server API:", error);
      return res.status(500).json({ error: error.message || "Lỗi khi gọi AI service." });
    }
  });

  // Vite middleware for development
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
