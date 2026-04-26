import express from "express";
import cors from "cors";
import dotenv from "dotenv";
import { fileURLToPath } from "url";
import { dirname, join } from "path";
import ocrRouter from "./routes/ocr.js";
import evalRouter from "./routes/eval.js";

dotenv.config();

const __dirname = dirname(fileURLToPath(import.meta.url));
const app = express();

app.use(cors());
app.use(express.json({ limit: "50mb" }));

app.use("/api/ocr", ocrRouter);
app.use("/api/eval", evalRouter);

/** 서버 상태 확인 */
app.get("/api/health", (_req, res) => {
  res.json({
    ok: true,
    gemini: !!process.env.GEMINI_API_KEY,
  });
});

const PORT = process.env.PORT || 3001;
app.listen(PORT, () => {
  console.log(`[서버] http://localhost:${PORT} 에서 실행 중`);
  if (!process.env.GEMINI_API_KEY) console.warn("[경고] GEMINI_API_KEY 가 .env 에 없습니다.");
});
