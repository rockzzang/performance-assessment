import express from "express";
import { execFile } from "child_process";
import { promisify } from "util";

const execFileAsync = promisify(execFile);
const router = express.Router();

/** JSON을 텍스트에서 추출 */
const extractJson = (text) => {
  try { return JSON.parse(text.trim()); } catch {}
  const cb = text.match(/```(?:json)?\s*([\s\S]*?)```/);
  if (cb) { try { return JSON.parse(cb[1].trim()); } catch {} }
  const s = text.indexOf("{"), e = text.lastIndexOf("}");
  if (s !== -1 && e !== -1) { try { return JSON.parse(text.slice(s, e + 1)); } catch {} }
  return null;
};

/**
 * POST /api/eval
 * body: { ocrText: string, settings: { subjectName, gradeType, maxScore, criteria, example } }
 * returns: { result: object }
 */
router.post("/", async (req, res) => {
  const { ocrText, settings } = req.body;
  if (!ocrText) return res.status(400).json({ error: "ocrText 가 없습니다." });

  const { subjectName, gradeType, maxScore, criteria, example } = settings || {};

  const gradeInstruction =
    gradeType === "ABCDE" ? "A/B/C/D/E 중 하나" :
    gradeType === "점수"  ? `0~${maxScore} 사이 정수` :
    "상/중상/중/중하/하 중 하나";

  const prompt = `수행평가 채점 보조 AI. OCR 텍스트를 분석하여 순수 JSON만 반환. 코드블럭·설명 없이 JSON만 출력.

[난이도 판별 — 제목에서 확인]
- "(중)" 포함 → "중"
- "(easy)" 포함 (대소문자 무관) → "하"
- 그 외 → "상"

반환 형식:
{"학번":"","이름":"","난이도":"상|중|하","수행제목":"","ocr원문":"","요약":"","평가등급":"${gradeInstruction}","점수":${gradeType === "점수" ? "정수" : "null"},"생기부문장":"3인칭 200자"}

---

[수행평가명] ${subjectName || "수행평가"}

[난이도별 평가 기준]
▶ 상: ${criteria?.상 || "충실성·논리·창의성 종합"}
▶ 중: ${criteria?.중 || "기본 개념·논리적 서술"}
▶ 하: ${criteria?.하 || "기본 개념·의견 표현"}
${
  example?.상 || example?.중 || example?.하
    ? `\n[생기부 예시]\n${example.상 ? "▶ 상: " + example.상 + "\n" : ""}${example.중 ? "▶ 중: " + example.중 + "\n" : ""}${example.하 ? "▶ 하: " + example.하 : ""}`
    : ""
}

[OCR 텍스트]
${ocrText}

JSON 반환.`;

  try {
    const { stdout } = await execFileAsync("claude", ["-p", prompt], {
      timeout: 60000,
      maxBuffer: 1024 * 1024,
    });

    const parsed = extractJson(stdout);
    if (!parsed) {
      return res.status(500).json({ error: `JSON 파싱 실패: ${stdout.slice(0, 120)}` });
    }
    if (!parsed.ocr원문) parsed.ocr원문 = ocrText;
    res.json({ result: parsed });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

export default router;
