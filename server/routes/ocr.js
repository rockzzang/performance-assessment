import express from "express";

const router = express.Router();
const GEMINI_MODEL = "gemini-2.0-flash";

/**
 * POST /api/ocr
 * body: { pageList: [{ b64: string, mime: string }] }
 * returns: { text: string }
 */
router.post("/", async (req, res) => {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    return res.status(500).json({ error: "서버에 GEMINI_API_KEY 가 설정되지 않았습니다." });
  }

  const { pageList } = req.body;
  if (!Array.isArray(pageList) || pageList.length === 0) {
    return res.status(400).json({ error: "pageList 가 비어 있습니다." });
  }

  const url = `https://generativelanguage.googleapis.com/v1beta/models/${GEMINI_MODEL}:generateContent?key=${apiKey}`;

  const parts = [
    ...pageList.map((pg) => ({
      inline_data: { mime_type: pg.mime, data: pg.b64 },
    })),
    {
      text:
        pageList.length > 1
          ? `이 수행평가 답안지는 ${pageList.length}페이지입니다. 모든 페이지에서 텍스트를 순서대로 빠짐없이 추출하세요.\n- 학번, 이름, 제목, 본문 내용 전부 포함\n- 페이지 순서 유지\n- OCR 텍스트만 출력 (설명 없이)`
          : `이 수행평가 답안지에서 모든 텍스트를 빠짐없이 추출하세요.\n- 학번, 이름, 제목, 본문 내용 전부 포함\n- OCR 텍스트만 출력 (설명 없이)`,
    },
  ];

  try {
    const geminiRes = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        contents: [{ parts }],
        generationConfig: { temperature: 0.1, maxOutputTokens: 4096 },
      }),
    });

    if (!geminiRes.ok) {
      const err = await geminiRes.json().catch(() => ({}));
      return res.status(geminiRes.status).json({
        error: err.error?.message || `Gemini HTTP ${geminiRes.status}`,
      });
    }

    const data = await geminiRes.json();
    const text = data.candidates?.[0]?.content?.parts?.[0]?.text || "";
    if (!text.trim()) {
      return res.status(500).json({ error: "Gemini 응답이 비어있습니다." });
    }

    res.json({ text: text.trim() });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

export default router;
