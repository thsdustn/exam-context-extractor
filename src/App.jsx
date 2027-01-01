// ExamContextExtractorPanel.jsx
// 고도화 버전: 알PDF OCR 텍스트 레이어 우선 + 부족 페이지 서버 Vision API 보완 기출문맥 추출기
// 기능:
// - 엑셀 단어장 업로드
// - 문제 소스 선택: 기출문제 PDF / MVP 단어장 PDF
// - DAY/범위 기준 단어 검색
// - 문맥 후보 추출
// - 빈칸화 / 보기 생성 / 후보 검수 / 문제 미리보기 자동 보정
// - 원문 PDF 페이지 전체 미리보기
// - 문제지 PDF / 정답지 PDF 생성
// - 엑셀 D~L열 저장
//
// 설치 필요:
// npm install pdfjs-dist jspdf html2canvas
//
// 서버 API 필요:
// - POST /api/extract-context-vision
// - 서버에서 OpenAI Vision / Google Vision / Mathpix 등 외부 Vision API를 호출하고 JSON 후보를 반환해야 합니다.
//
// MVP PDF 참고:
// - 이미지형 PDF는 브라우저 OCR만으로 안정적인 자동 추출이 어렵습니다.
// - 알PDF OCR 텍스트 레이어를 1차로 사용하고, 부족한 페이지/누락 단어만 서버 Vision API로 보완 분석합니다.
// - React에는 API 키를 넣지 않고, 서버 API가 Vision API 키를 안전하게 보관해야 합니다.
//
// Vite 기준 사용 예:
// import ExamContextExtractorPanel from "./ExamContextExtractorPanel";
// <ExamContextExtractorPanel />

import React, { useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import { createPortal } from "react-dom";
import {
  Check,
  ChevronLeft,
  ChevronRight,
  Download,
  FileSpreadsheet,
  FileText,
  Filter,
  HelpCircle,
  Loader2,
  Pencil,
  Play,
  Printer,
  RefreshCw,
  Search,
  Settings,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import html2canvas from "html2canvas";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorker from "pdfjs-dist/build/pdf.worker.min.mjs?url";

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

const DAY_SIZE = 50;

const SAMPLE_FALLBACK_WORDS = [
  { no: 1, en: "abhor", ko: "몹시 싫어하다, 혐오하다" },
  { no: 2, en: "illicit", ko: "불법의, 부정한" },
  { no: 3, en: "plausible", ko: "그럴듯한, 타당한 것 같은" },
  { no: 4, en: "differ", ko: "다르다, 의견이 다르다" },
  { no: 5, en: "request", ko: "요청하다, 요구하다" },
  { no: 6, en: "shallow", ko: "얕은, 피상적인" },
  { no: 7, en: "pact", ko: "협정, 조약" },
  { no: 8, en: "adequate", ko: "충분한, 적절한" },
  { no: 9, en: "zeal", ko: "열의, 열정" },
  { no: 10, en: "tacit", ko: "암묵적인" },
];

const SOURCE_MODES = [
  {
    id: "exam",
    title: "기출문제 PDF",
    badge: "기출 버전",
    desc: "업로드한 기출문제 PDF에서 실제 단어 문맥을 찾아 빈칸 문제로 만듭니다.",
  },
  {
    id: "mvp",
    title: "MVP 단어장 PDF",
    badge: "MVP 버전",
    desc: "MVP 단어장 PDF의 예문/해석 구조를 기반으로 문제를 만들 준비 모드입니다.",
  },
];

const STEPS = [
  { id: "upload", label: "단어장 업로드", icon: Upload },
  { id: "day", label: "DAY 선택", icon: FileSpreadsheet },
  { id: "extract", label: "기출문맥 추출", icon: Search },
  { id: "review", label: "추출 결과 검토", icon: FileText },
  { id: "generate", label: "문제 생성", icon: Pencil },
  { id: "export", label: "내보내기", icon: Download },
];

const DEFAULT_EXPORT_SETTINGS = {
  title: "기출문맥 빈칸 문제",
  subTitle: "다음 글의 빈칸에 들어갈 말로 가장 적절한 것을 고르시오.",
  answerTitle: "기출문맥 빈칸 문제 정답지",
  testSourceLabel: "",
  questionCountMode: "10",
  questionCount: 10,
  questionOutputType: "multipleChoice",
  showDate: true,
  showDay: true,
  showQuestionCount: true,
  showQuestionSourceLabel: true,
  showAnswerSource: false,
  showAnswerPageNo: false,
  showMeaning: true,
  showTranslation: true,
  showMemo: false,
  layoutMode: "one",
  questionFontSize: 8.2,
  questionLineHeight: 1.2,
  questionItemGap: 5,
  answerFontSize: 9.5,
  answerLineHeight: 1.35,
  answerItemGap: 7,
  contextMaxLength: 190,
  autoFit: true,
};

const EXTRACTION_MODES = [
  {
    id: "vision-first-ocr-assist",
    title: "Vision API 우선 + OCR 보조",
    desc: "PDF 페이지 이미지를 Vision API로 먼저 분석하고, 누락/실패 시 OCR 텍스트 레이어를 보조로 사용합니다.",
  },
  {
    id: "vision-only",
    title: "Vision API만 사용",
    desc: "OCR 텍스트 후보를 사용하지 않고 Vision API 결과만 사용합니다.",
  },
  {
    id: "ocr-only",
    title: "OCR 텍스트만 사용",
    desc: "서버 Vision API를 호출하지 않고 PDF 텍스트 레이어만 사용합니다.",
  },
];

const DEFAULT_EXTRACTION_MODE = "vision-first-ocr-assist";
const VISION_CONTEXT_API_ENDPOINT = "/api/extract-context-vision";
const VISION_FALLBACK_RENDER_SCALE = 2;
const VISION_FALLBACK_MAX_PAGES = 24;
const VISION_PAGE_NEIGHBOR_SPAN = 1;

function cx(...items) {
  return items.filter(Boolean).join(" ");
}

function escapeRegex(value) {
  return String(value || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function normalizeEnglishWord(value) {
  return String(value || "").toLowerCase().replace(/[^a-z]/g, "");
}

function getWordForms(targetWord) {
  const base = normalizeEnglishWord(targetWord);
  if (!base) return [];

  const forms = new Set([base]);

  forms.add(`${base}s`);

  if (/(s|x|z|ch|sh|o)$/.test(base)) {
    forms.add(`${base}es`);
  }

  if (base.endsWith("y") && base.length > 2 && !/[aeiou]y$/.test(base)) {
    forms.add(`${base.slice(0, -1)}ies`);
    forms.add(`${base.slice(0, -1)}ied`);
  }

  if (base.endsWith("e") && base.length > 2) {
    forms.add(`${base}d`);
    forms.add(`${base.slice(0, -1)}ing`);
  } else {
    forms.add(`${base}ed`);
    forms.add(`${base}ing`);

    const last = base.at(-1);
    const prev = base.at(-2);
    const prev2 = base.at(-3);

    if (
      base.length >= 3 &&
      /[bcdfghjklmnpqrstvz]/.test(last) &&
      /[aeiou]/.test(prev) &&
      /[bcdfghjklmnpqrstvwxyz]/.test(prev2) &&
      !/[wxy]/.test(last)
    ) {
      forms.add(`${base}${last}ed`);
      forms.add(`${base}${last}ing`);
    }
  }

  return [...forms].filter(Boolean).sort((a, b) => b.length - a.length);
}

function getTargetWordFormRegex(targetWord, flags = "i") {
  const forms = getWordForms(targetWord);
  if (!forms.length) return null;

  return new RegExp(`\\b(?:${forms.map(escapeRegex).join("|")})\\b`, flags);
}

function isTargetWordFormInSentence(sentence, targetWord) {
  const regex = getTargetWordFormRegex(targetWord, "i");
  return Boolean(regex && regex.test(String(sentence || "")));
}

function blankTargetWordWithForms(text, targetWord) {
  const regex = getTargetWordFormRegex(targetWord, "gi");
  if (!regex) return String(text || "");
  return String(text || "").replace(regex, "______");
}

function shuffle(items) {
  return [...items].sort(() => Math.random() - 0.5);
}

function toCircleNumber(value) {
  const circles = [
    "",
    "①", "②", "③", "④", "⑤", "⑥", "⑦", "⑧", "⑨", "⑩",
    "⑪", "⑫", "⑬", "⑭", "⑮", "⑯", "⑰", "⑱", "⑲", "⑳",
  ];

  return circles[value] || String(value);
}

function makeId(prefix = "id") {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function pickCell(row, names, fallbackIndex) {
  for (const name of names) {
    if (row[name] !== undefined && row[name] !== null && row[name] !== "") return row[name];
  }

  return row[fallbackIndex];
}

function normalizeExcelHeader(value) {
  return String(value || "")
    .replace(/\s+/g, "")
    .replace(/[()[\]{}]/g, "")
    .toLowerCase();
}

function getExcelHeaderInfo(rows) {
  const safeRows = Array.isArray(rows) ? rows : [];
  const headerRowIndex = safeRows.findIndex((row) => {
    const joined = (Array.isArray(row) ? row : []).map((cell) => String(cell || "").trim()).join(" ");
    return /단어/.test(joined) && /(뜻|의미|한국어)/.test(joined);
  });

  const headerRow = headerRowIndex >= 0 ? safeRows[headerRowIndex] : [];
  const headerMap = new Map();

  (Array.isArray(headerRow) ? headerRow : []).forEach((cell, index) => {
    const key = normalizeExcelHeader(cell);
    if (key) headerMap.set(key, index);
  });

  return {
    headerRowIndex,
    headerMap,
  };
}

function getExcelCell(row, headerMap, headerNames, fallbackIndex) {
  let hasHeader = false;

  for (const name of headerNames) {
    const key = normalizeExcelHeader(name);
    if (headerMap.has(key)) {
      hasHeader = true;
      const value = row[headerMap.get(key)];
      if (value !== undefined && value !== null && value !== "") return value;
    }
  }

  // 제목이 있는 칸이 비어 있으면 옆 칸의 값을 대신 읽지 않는다.
  if (hasHeader) return "";

  if (Number.isInteger(fallbackIndex)) {
    return row[fallbackIndex];
  }

  return "";
}

function parseDayNoFromExcelValue(dayValue, noValue) {
  const dayText = String(dayValue || "").trim();
  const dayMatch = dayText.match(/day\s*0*(\d+)/i) || dayText.match(/^0*(\d+)$/);

  if (dayMatch) return Number(dayMatch[1]) || 1;

  const no = Number(String(noValue || "").replace(/[^\d]/g, "")) || 1;
  return Math.floor((no - 1) / DAY_SIZE) + 1;
}

function hasStoredExcelProblemData(item) {
  return Boolean(
    cleanPdfText(item?.storedExample || "") ||
    cleanPdfText(item?.storedBlankQuestion || "") ||
    cleanPdfText(item?.storedTranslation || "")
  );
}

function parseVocabularyRows(rows) {
  const safeRows = Array.isArray(rows) ? rows : [];
  const { headerRowIndex, headerMap } = getExcelHeaderInfo(safeRows);

  return safeRows
    .map((row, index) => {
      if (!Array.isArray(row)) return null;
      if (index === headerRowIndex) return null;

      const hasDayColumn =
        headerMap.has(normalizeExcelHeader("DAY")) ||
        /^day\s*\d+/i.test(String(row[1] || "").trim());

      const no = getExcelCell(row, headerMap, ["번호", "No", "NO", "no"], 0) ?? index + 1;
      const dayValue = getExcelCell(row, headerMap, ["DAY", "Day", "day"], hasDayColumn ? 1 : null);
      const en = getExcelCell(row, headerMap, ["단어", "영어", "영단어", "word", "Word", "en"], hasDayColumn ? 2 : 1);
      const ko = getExcelCell(row, headerMap, ["뜻", "한국어", "의미", "meaning", "Meaning", "ko"], hasDayColumn ? 3 : 2);

      if (!en || !ko || String(en).trim() === "단어") return null;

      const safeNo = Number(String(no).replace(/[^\d]/g, "")) || index + 1;
      const dayNo = parseDayNoFromExcelValue(dayValue, safeNo);

      const storedExample = getExcelCell(
        row,
        headerMap,
        ["예문", "추출 예문 / 기출 문맥", "추출예문", "기출문맥", "context", "example"],
        hasDayColumn ? 4 : 3
      );

      const storedTranslation = getExcelCell(
        row,
        headerMap,
        ["해석", "예문 해석", "translation", "explanation"],
        hasDayColumn ? 5 : 4
      );

      const storedPdfPage = getExcelCell(
        row,
        headerMap,
        ["PDF 페이지", "PDF페이지", "페이지", "page", "pageNo"],
        hasDayColumn ? 6 : 6
      );

      const storedBlankQuestion = getExcelCell(
        row,
        headerMap,
        ["빈칸 문제", "빈칸문제", "blankQuestion", "question"],
        hasDayColumn ? 7 : 7
      );

      const storedAnswer = getExcelCell(
        row,
        headerMap,
        ["정답", "answer"],
        hasDayColumn ? 8 : 9
      );

      const sourceExamName = getExcelCell(
        row,
        headerMap,
        ["출제 학교", "출제학교", "출제 학교/시험명", "시험명", "sourceExamName"],
        hasDayColumn ? 9 : 12
      );

      const item = {
        no: safeNo,
        rowIndex: index,
        rowNumber: index + 1,
        dayNo,
        en: String(en).trim(),
        ko: String(ko).trim(),
        storedExample: cleanPdfText(storedExample || ""),
        storedTranslation: cleanPdfText(storedTranslation || ""),
        storedPdfPage: storedPdfPage || "",
        storedBlankQuestion: cleanPdfText(storedBlankQuestion || ""),
        storedAnswer: cleanPdfText(storedAnswer || ""),
        sourceExamName: cleanPdfText(sourceExamName || ""),
      };

      return {
        ...item,
        hasStoredProblem: hasStoredExcelProblemData(item),
      };
    })
    .filter(Boolean);
}

function splitIntoDayOptions(words) {
  const count = Math.max(1, Math.ceil((words?.length || 0) / DAY_SIZE));
  return Array.from({ length: count }, (_, idx) => {
    const dayNo = idx + 1;
    const startNo = idx * DAY_SIZE + 1;
    const endNo = Math.min((idx + 1) * DAY_SIZE, words.length || (idx + 1) * DAY_SIZE);

    return {
      dayNo,
      label: `DAY ${dayNo}`,
      startNo,
      endNo,
    };
  });
}

function cleanPdfText(text) {
  return String(text || "")
    .replace(/\u0000/g, " ")
    .replace(/\s+/g, " ")
    .replace(/([a-z])-\s+([a-z])/gi, "$1$2")
    .replace(/\s+([,.;:!?])/g, "$1")
    .replace(/([(\[{])\s+/g, "$1")
    .replace(/\s+([)\]}])/g, "$1")
    .trim();
}

function splitSentences(text) {
  const cleaned = cleanPdfText(text);
  const matches = cleaned.match(/[^.!?]+[.!?]+|[^.!?]+$/g) || [];
  return matches
    .map((item) => item.trim())
    .filter((item) => item.length >= 12);
}

function countEnglishLetters(text) {
  return (String(text || "").match(/[A-Za-z]/g) || []).length;
}

function countKoreanLetters(text) {
  return (String(text || "").match(/[가-힣]/g) || []).length;
}

function getWeirdCharacterCount(text) {
  return (String(text || "").match(/[^\x00-\x7F가-힣\s.,;:'"!?()[\]{}\-—–/]/g) || []).length;
}

function getContextQuality(contextText, targetWord) {
  const text = cleanPdfText(contextText);
  const letters = countEnglishLetters(text);
  const korean = countKoreanLetters(text);
  const weird = getWeirdCharacterCount(text);
  const length = text.length;
  const sentenceCount = splitSentences(text).length;
  const hasTarget = isTargetWordFormInSentence(text, targetWord);

  let score = 0;

  if (hasTarget) score += 40;
  if (sentenceCount >= 1) score += 8;
  if (sentenceCount >= 2) score += 20;
  if (sentenceCount >= 3) score += 10;
  if (length >= 55) score += 8;
  if (length >= 90) score += 10;
  if (length >= 120) score += 8;
  if (letters >= 35) score += 6;
  if (letters >= 65) score += 10;
  if (weird === 0) score += 10;
  if (weird >= 3) score -= 15;
  if (weird >= 8) score -= 35;
  if (korean > 0) score -= 35;
  if (length < 28) score -= 20;
  if (!hasTarget) score -= 100;

  const confidence =
    score >= 92 && hasTarget && weird === 0 && length >= 55
      ? "최상"
      : score >= 78
        ? "상"
        : score >= 58
          ? "중"
          : "주의";

  return {
    score,
    confidence,
    sentenceCount,
    length,
    weird,
    hasTarget,
  };
}

function getMinScoreByConfidence(minConfidence) {
  if (minConfidence === "최상") return 92;
  if (minConfidence === "상") return 78;
  if (minConfidence === "중") return 58;
  return 0;
}

function getConfidenceBadgeClass(confidence) {
  if (confidence === "최상") return "bg-emerald-50 text-emerald-700";
  if (confidence === "상") return "bg-green-50 text-green-700";
  if (confidence === "중") return "bg-blue-50 text-blue-700";
  return "bg-amber-50 text-amber-700";
}
function blankTargetWord(text, targetWord) {
  return blankTargetWordWithForms(text, targetWord);
}

function findTargetSentence(contextSentences, targetWord) {
  return contextSentences.find((sentence) => isTargetWordFormInSentence(sentence, targetWord)) || contextSentences[0] || "";
}

function getTextMatchBoxes(page, targetWord) {
  const targetKey = normalizeEnglishWord(targetWord);
  if (!page || !targetKey) return [];

  const viewportWidth = Number(page.viewportWidth || page.width) || 0;
  const viewportHeight = Number(page.viewportHeight || page.height) || 0;
  const ocrScale = Number(page.ocrScale || page.renderScale || 1) || 1;

  const ocrBoxes = Array.isArray(page.ocrWords)
    ? page.ocrWords
        .filter((item) => {
          const key = normalizeEnglishWord(item.text || item.str);
          return key === targetKey || key.includes(targetKey);
        })
        .map((item) => {
          const x0 = Number(item.x0) || 0;
          const y0 = Number(item.y0) || 0;
          const x1 = Number(item.x1) || x0 + 10;
          const y1 = Number(item.y1) || y0 + 10;
          const baseX0 = x0 / ocrScale;
          const baseY0 = y0 / ocrScale;
          const baseX1 = x1 / ocrScale;
          const baseY1 = y1 / ocrScale;

          return {
            x: baseX0,
            y: Math.max(0, viewportHeight - baseY1),
            width: Math.max(10, baseX1 - baseX0),
            height: Math.max(10, baseY1 - baseY0),
            viewportWidth,
            viewportHeight,
            text: item.text || item.str || "",
            source: "ocr",
          };
        })
    : [];

  if (ocrBoxes.length) return ocrBoxes;
  if (!Array.isArray(page.textItems)) return [];

  return page.textItems
    .filter((item) => {
      const key = normalizeEnglishWord(item.str);
      return key === targetKey || key.includes(targetKey);
    })
    .map((item) => ({
      x: Number(item.x) || 0,
      y: Number(item.y) || 0,
      width: Math.max(8, Number(item.width) || String(item.str || "").length * 6),
      height: Math.max(8, Number(item.height) || 10),
      viewportWidth,
      viewportHeight,
      text: item.str || "",
      source: "pdf-text",
    }));
}

function getCommonPrefixLength(a, b) {
  const first = normalizeEnglishWord(a);
  const second = normalizeEnglishWord(b);
  let count = 0;

  while (count < first.length && count < second.length && first[count] === second[count]) {
    count += 1;
  }

  return count;
}

function getLetterOverlapScore(a, b) {
  const first = normalizeEnglishWord(a);
  const second = normalizeEnglishWord(b);
  if (!first || !second) return 0;

  const counts = {};
  for (const ch of first) counts[ch] = (counts[ch] || 0) + 1;

  let score = 0;
  for (const ch of second) {
    if (counts[ch] > 0) {
      score += 1;
      counts[ch] -= 1;
    }
  }

  return score;
}

function getLongestCommonSubstringLength(a, b) {
  const first = normalizeEnglishWord(a);
  const second = normalizeEnglishWord(b);
  let best = 0;

  for (let i = 0; i < first.length; i += 1) {
    for (let j = 0; j < second.length; j += 1) {
      let size = 0;

      while (first[i + size] && second[j + size] && first[i + size] === second[j + size]) {
        size += 1;
      }

      best = Math.max(best, size);
    }
  }

  return best;
}

function getSpellingSimilarityScore(targetWord, candidateWord, difficulty = "hard") {
  const target = normalizeEnglishWord(targetWord);
  const candidate = normalizeEnglishWord(candidateWord);
  if (!target || !candidate || target === candidate) return -Infinity;

  const prefix = getCommonPrefixLength(target, candidate);
  const lengthDiff = Math.abs(target.length - candidate.length);
  const overlap = getLetterOverlapScore(target, candidate);
  const longestRun = getLongestCommonSubstringLength(target, candidate);

  let score = 0;

  if (prefix >= 4) score += difficulty === "extreme" ? 250 + prefix * 48 : 190 + prefix * 38;
  else if (prefix >= 3) score += difficulty === "extreme" ? 185 + prefix * 32 : 160 + prefix * 35;
  else if (prefix === 2) score += difficulty === "extreme" ? 70 : 95;
  else if (prefix === 1) score += difficulty === "extreme" ? 8 : 35;

  score += Math.max(0, 45 - lengthDiff * (difficulty === "extreme" ? 10 : 7));
  score += overlap * (difficulty === "extreme" ? 4 : 5);

  if (longestRun >= 4) score += difficulty === "extreme" ? 90 : 45;
  else if (longestRun >= 3) score += difficulty === "extreme" ? 55 : 25;

  if (target.includes(candidate) || candidate.includes(target)) score += difficulty === "extreme" ? 20 : 35;
  if (target[0] === candidate[0]) score += difficulty === "extreme" ? 6 : 18;
  if (target.at(-1) === candidate.at(-1)) score += 8;

  return score;
}

function getUniqueWordCandidates(words, answerWord) {
  const answerKey = normalizeEnglishWord(answerWord);
  const seen = new Set();

  return (Array.isArray(words) ? words : [])
    .filter((item) => item?.en)
    .filter((item) => {
      const key = normalizeEnglishWord(item.en);
      if (!key || key === answerKey || seen.has(key)) return false;
      seen.add(key);
      return true;
    });
}

function pickWrongOptions(answerWord, dayWords, allWords, difficulty = "normal", count = 3) {
  const selectedDayWords = Array.isArray(dayWords) && dayWords.length ? dayWords : [];
  const fullWords = Array.isArray(allWords) && allWords.length ? allWords : selectedDayWords;
  const source = difficulty === "easy" ? selectedDayWords : fullWords;
  const candidates = getUniqueWordCandidates(source, answerWord.en);
  const used = new Set([normalizeEnglishWord(answerWord.en)]);
  const selected = [];

  if (difficulty === "hard" || difficulty === "extreme") {
    const scored = candidates
      .map((item) => ({
        item,
        score: getSpellingSimilarityScore(answerWord.en, item.en, difficulty),
      }))
      .filter(({ score }) => score > (difficulty === "extreme" ? 55 : 0))
      .sort((a, b) => b.score - a.score)
      .map(({ item }) => item);

    scored.forEach((item) => {
      const key = normalizeEnglishWord(item.en);

      if (selected.length < count && !used.has(key)) {
        selected.push(item);
        used.add(key);
      }
    });
  }

  shuffle(candidates).forEach((item) => {
    const key = normalizeEnglishWord(item.en);

    if (selected.length < count && !used.has(key)) {
      selected.push(item);
      used.add(key);
    }
  });

  shuffle(SAMPLE_FALLBACK_WORDS).forEach((item) => {
    const key = normalizeEnglishWord(item.en);

    if (selected.length < count && !used.has(key) && key !== normalizeEnglishWord(answerWord.en)) {
      selected.push(item);
      used.add(key);
    }
  });

  return selected.slice(0, count);
}

function buildOptions(answerWord, dayWords, allWords, difficulty = "normal") {
  const wrongOptions = pickWrongOptions(answerWord, dayWords, allWords, difficulty, 3);
  const options = shuffle([answerWord, ...wrongOptions].slice(0, 4));
  const answerIndex = options.findIndex((item) => normalizeEnglishWord(item.en) === normalizeEnglishWord(answerWord.en));

  return {
    options,
    answerIndex: answerIndex >= 0 ? answerIndex : 0,
  };
}

// 엑셀 내보내기 오류("Invalid array length") 수정: 원본 테마(theme1.xml)는 버리고 기본 테마로 저장
// 한글 테마 이름("Office 테마")이 내보낼 때마다 깨지며 계속 커지던 문제 · 셀 값·열 너비·행 순서는 그대로
function dropWorkbookThemeRaw(workbook) {
  if (workbook && workbook.Themes && typeof workbook.Themes === "object") {
    delete workbook.Themes.raw;
  }

  return workbook;
}

async function readExcelVocabulary(file) {
  const buffer = await file.arrayBuffer();
  const workbook = dropWorkbookThemeRaw(XLSX.read(buffer, { type: "array", cellStyles: true }));
  const firstSheetName = workbook.SheetNames[0];

  if (!firstSheetName) {
    throw new Error("엑셀 시트를 찾을 수 없습니다.");
  }

  const sheet = workbook.Sheets[firstSheetName];

  // header: 1로 읽어야 A/B/C열 기준과 기존 행 순서를 안정적으로 유지할 수 있습니다.
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
  const parsed = parseVocabularyRows(rows);

  if (!parsed.length) {
    throw new Error("단어장 데이터를 찾을 수 없습니다. A열 번호, B열 단어, C열 뜻 구조인지 확인해주세요.");
  }

  return {
    words: parsed,
    workbook,
    sheetName: firstSheetName,
    rows,
  };
}

function cloneWorkbook(workbook) {
  const arrayBuffer = XLSX.write(workbook, { bookType: "xlsx", type: "array" });
  return dropWorkbookThemeRaw(XLSX.read(arrayBuffer, { type: "array", cellStyles: true }));
}

function getSafeFileBaseName(fileName, fallback = "MVP1") {
  return String(fileName || fallback)
    .replace(/\.[^.]+$/g, "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .trim() || fallback;
}

function getTodayFileString() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}-${String(now.getDate()).padStart(2, "0")}`;
}

function getTodayKoreanString() {
  return new Date().toLocaleDateString("ko-KR", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  });
}

function getExcelRowIndexForCandidate(candidate, words) {
  const matched = (words || []).find((word) => Number(word.no) === Number(candidate.no));

  if (Number.isInteger(matched?.rowIndex)) return matched.rowIndex;

  return Math.max(1, Number(candidate.no) || 1);
}

async function renderPdfPageToImageData(page, scale = 2) {
  const baseViewport = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale });
  const canvas = document.createElement("canvas");
  const context = canvas.getContext("2d");

  canvas.width = viewport.width;
  canvas.height = viewport.height;

  await page.render({
    canvasContext: context,
    viewport,
  }).promise;

  return {
    imageDataUrl: canvas.toDataURL("image/png"),
    width: canvas.width,
    height: canvas.height,
    viewportWidth: baseViewport.width,
    viewportHeight: baseViewport.height,
    renderScale: scale,
  };
}

function getOcrRawLines(text) {
  return String(text || "")
    .split(/\r?\n+/)
    .map((line) => cleanPdfText(line))
    .filter(Boolean);
}

function hasOcrNoise(text) {
  const safeText = String(text || "");

  if (!safeText.trim()) return false;

  const noisePatterns = [
    /（묘W3/i,
    /（표W3/i,
    /（ZW3/i,
    /（ZWB/i,
    /（대째/i,
    /\bGEQ\b/i,
    /\bGHD\b/i,
    /\bCQ9\b/i,
    /\bQD9\b/i,
    /\bEWa\b/i,
    /\bHWa\b/i,
    /\bCE0\b/i,
    /\bCEO\b/i,
    /\bDntjujJan\b/i,
    /[□■◆◇▲△▶▷]{2,}/,
  ];

  if (noisePatterns.some((pattern) => pattern.test(safeText))) return true;

  const weirdCount = getWeirdCharacterCount(safeText);
  const englishCount = countEnglishLetters(safeText);
  const koreanCount = countKoreanLetters(safeText);
  const length = cleanPdfText(safeText).length;

  if (length >= 20 && weirdCount >= 8) return true;
  if (length >= 30 && weirdCount > Math.max(8, (englishCount + koreanCount) * 0.18)) return true;

  return false;
}

function isMvpReviewPage(pageOrText) {
  const text = typeof pageOrText === "string"
    ? pageOrText
    : [
        pageOrText?.text,
        pageOrText?.pdfText,
        pageOrText?.visionText,
        ...(Array.isArray(pageOrText?.rawLines) ? pageOrText.rawLines : []),
      ].filter(Boolean).join(" ");

  return /REVIEW\s*TEST/i.test(text) ||
    /Write\s+the\s+meaning/i.test(text) ||
    /Choose\s+the\s+synonym/i.test(text) ||
    /Choose\s+the\s+synonym\s+of\s+the\s+following\s+words/i.test(text);
}

function isMvpMeaningOrMetaLine(text) {
  const safeText = cleanPdfText(text);
  if (!safeText) return true;

  const koreanCount = countKoreanLetters(safeText);
  const englishCount = countEnglishLetters(safeText);

  if (koreanCount > 0) return true;
  if (/^\s*\[[^\]]+\]\s*$/.test(safeText)) return true;
  if (/^\s*(n|v|a|ad|adv|vt|vi|prep|conj)\.\s/i.test(safeText)) return true;
  if (/^\s*(n|v|a|ad|adv|vt|vi)\s*[.．]/i.test(safeText)) return true;
  if (/^\s*\d{4}\s*[★*]+\s*$/.test(safeText)) return true;
  if (/^\s*[A-Za-z-]+\s*\[[^\]]+\]\s*$/.test(safeText)) return true;
  if (/=\s*[A-Za-z]/.test(safeText) && englishCount < 120) return true;
  if (/REVIEW\s*TEST|Write\s+the\s+meaning|Choose\s+the\s+synonym/i.test(safeText)) return true;

  return false;
}

function hasMvpForbiddenProblemText(text) {
  const safeText = cleanPdfText(text);
  if (!safeText) return true;
  if (countKoreanLetters(safeText) > 0) return true;
  if (isMvpReviewPage(safeText)) return true;
  if (isMvpMeaningOrMetaLine(safeText)) return true;
  return false;
}

function isMvpSentenceCandidate(sentence, targetWord) {
  const safeSentence = cleanPdfText(sentence);
  if (!safeSentence || !targetWord) return false;
  if (safeSentence.length < 20) return false;
  if (countKoreanLetters(safeSentence) > 0) return false;
  if (!isTargetWordFormInSentence(safeSentence, targetWord)) return false;
  if (isMvpReviewPage(safeSentence)) return false;
  if (isMvpMeaningOrMetaLine(safeSentence)) return false;
  return true;
}

function getMvpTextSourcesFromPage(page) {
  const rawLines = Array.isArray(page?.rawLines) ? page.rawLines : [];
  const visionItems = Array.isArray(page?.visionItems) ? page.visionItems : [];

  return [
    page?.visionText,
    page?.text,
    page?.pdfText,
    rawLines.join("\n"),
    ...visionItems.flatMap((item) => [
      item?.exampleSentence,
      item?.targetSentence,
      item?.sentence,
      item?.example,
      item?.contextText,
      item?.context,
      item?.originalText,
    ]),
  ].filter(Boolean);
}

function findMvpTranslationBySentence(lines, sentence) {
  const rawLines = Array.isArray(lines) ? lines : [];
  const safeSentence = cleanPdfText(sentence);
  const key = safeSentence.slice(0, 20).toLowerCase();
  const lineIndex = rawLines.findIndex((line) => cleanPdfText(line).toLowerCase().includes(key));

  if (lineIndex >= 0) {
    return findMvpTranslation(rawLines, lineIndex);
  }

  return "";
}

function getKoreanInitialChar(value) {
  const text = String(value || "").trim();
  const initialList = ["ㄱ", "ㄲ", "ㄴ", "ㄷ", "ㄸ", "ㄹ", "ㅁ", "ㅂ", "ㅃ", "ㅅ", "ㅆ", "ㅇ", "ㅈ", "ㅉ", "ㅊ", "ㅋ", "ㅌ", "ㅍ", "ㅎ"];
  const firstKorean = [...text].find((char) => /[가-힣]/.test(char));

  if (!firstKorean) return "";

  const code = firstKorean.charCodeAt(0) - 0xac00;
  if (code < 0 || code > 11171) return "";

  return initialList[Math.floor(code / 588)] || "";
}

function getShortSourceExamLabel(value) {
  const text = String(value || "").trim();
  if (!text) return "";

  const year = text.match(/\b(19|20)\d{2}\b/)?.[0] || "";
  const cleanedSchoolText = text
    .replace(/\b(19|20)\d{2}\b/g, " ")
    .replace(/학년도|년도|대학|대학교|기출|편입|영어|문제/gi, " ")
    .replace(/\s+/g, " ")
    .trim();

  const initial = getKoreanInitialChar(cleanedSchoolText || text);
  const fallback = cleanedSchoolText || text;

  if (year && initial) return `${year} ${initial}`;
  if (year) return year;
  if (initial) return initial;

  return fallback.slice(0, 6);
}

function findMvpTranslationAfterLine(lines, lineIndex) {
  const rawLines = Array.isArray(lines) ? lines : [];

  for (let i = Math.max(0, Number(lineIndex) + 1); i < Math.min(rawLines.length, Number(lineIndex) + 7); i += 1) {
    const line = cleanPdfText(rawLines[i] || "");
    if (!line) continue;

    if (/^\s*\d{4}\b/.test(line)) break;
    if (/=/.test(line) && countKoreanLetters(line) === 0) break;
    if (/^\s*(n|v|vt|vi|a|ad|adv|prep|conj)\.?\s/i.test(line) && countKoreanLetters(line) === 0) break;

    const koreanCount = countKoreanLetters(line);
    const englishCount = countEnglishLetters(line);

    if (koreanCount >= 4 && englishCount < Math.max(18, koreanCount * 1.5)) {
      return line;
    }
  }

  return "";
}


function getMvpOcrSourceLines(pageOrText) {
  const isObject = pageOrText && typeof pageOrText === "object";
  const rawLines = isObject && Array.isArray(pageOrText.rawLines) ? pageOrText.rawLines : [];
  const sourceText = isObject
    ? [pageOrText.visionText, pageOrText.text, pageOrText.pdfText].filter(Boolean).join("\n")
    : String(pageOrText || "");

  const sourceLines = rawLines.length ? rawLines : String(sourceText || "").split(/\r?\n+/);

  return sourceLines
    .flatMap((line) => String(line || "").replace(/(\b\d{4}\b)/g, "\n$1 ").split(/\r?\n+/))
    .map((line) => cleanPdfText(line))
    .filter(Boolean);
}

function cleanMvpOcrExampleText(text) {
  return cleanPdfText(
    String(text || "")
      .replace(/\[[^\]\n]{1,40}[\]\)]/g, " ")
      .replace(/\([A-Za-z]{1,12}:[^)]+?\)/g, " ")
      .replace(/\bMVP\s*Vol\.?\s*1\b/gi, " ")
      .replace(/\bDAY\s+\d+\b/gi, " ")
      .replace(/[★☆*]{1,5}/g, " ")
      .replace(/[□■◆◇▲△▶▷]/g, " ")
      .replace(/\s+/g, " ")
  );
}

function splitMvpOcrWordBlocks(lines) {
  const safeLines = Array.isArray(lines) ? lines : [];
  const blocks = [];
  let current = [];

  safeLines.forEach((rawLine) => {
    const line = cleanPdfText(rawLine);
    if (!line) return;

    const hasWordNumber = /\b\d{4}\b/.test(line);

    if (hasWordNumber && current.length) {
      blocks.push(current);
      current = [line];
      return;
    }

    current.push(line);
  });

  if (current.length) blocks.push(current);

  return blocks
    .map((blockLines) => ({
      lines: blockLines,
      text: cleanMvpOcrExampleText(blockLines.join(" ")),
    }))
    .filter((block) => block.text);
}

function removeMvpLeadingHeadword(line, targetWord) {
  const safeLine = cleanMvpOcrExampleText(line);
  const forms = getWordForms(targetWord);
  if (!forms.length) return safeLine;

  const headwordRegex = new RegExp(`^\\s*(?:\\d{4}\\s*)?(?:${forms.map(escapeRegex).join("|")})\\s+(?=[A-Z"“‘])`, "i");
  return cleanMvpOcrExampleText(safeLine.replace(headwordRegex, ""));
}

function isMvpHardStopLine(line) {
  const safeLine = cleanPdfText(line);
  if (!safeLine) return true;
  if (countKoreanLetters(safeLine) > 0) return true;
  if (/=/.test(safeLine)) return true;
  if (isMvpReviewPage(safeLine)) return true;
  if (/^\s*\d{4}\b/.test(safeLine)) return true;
  if (/^\s*(n|v|vt|vi|a|ad|adv|prep|conj)\.?\s/i.test(safeLine)) return true;
  if (/^\s*(cf|syn|ant)\.?\s/i.test(safeLine)) return true;
  return false;
}

function extractEnglishSentencesFromMvpBlock(blockText) {
  const safeText = cleanMvpOcrExampleText(blockText);
  const sentenceMatches =
    safeText.match(/["“‘]?\b[A-Z][A-Za-z0-9,'"“”‘’()\-:;/$%\s]+?[.!?]/g) || [];

  return sentenceMatches
    .map((sentence) => cleanMvpOcrExampleText(sentence))
    .filter(Boolean);
}

function isCleanMvpExampleSentence(sentence, targetWord) {
  const safeSentence = cleanMvpOcrExampleText(sentence);
  if (!safeSentence || !targetWord) return false;
  if (safeSentence.length < 35) return false;
  if (countKoreanLetters(safeSentence) > 0) return false;
  if (!isTargetWordFormInSentence(safeSentence, targetWord)) return false;
  if (isMvpReviewPage(safeSentence)) return false;
  if (/=/.test(safeSentence)) return false;
  if (/^\s*\d{4}\b/.test(safeSentence)) return false;
  if (/^\s*(n|v|vt|vi|a|ad|adv|prep|conj)\.?\s/i.test(safeSentence)) return false;
  if (/^\s*(cf|syn|ant)\.?\s/i.test(safeSentence)) return false;
  if (/^\s*[A-Za-z-]+\s*\[[^\]]+[\]\)]?\s*/.test(safeSentence)) return false;

  const englishCount = countEnglishLetters(safeSentence);
  const weirdCount = getWeirdCharacterCount(safeSentence);

  if (englishCount < 28) return false;
  if (weirdCount > Math.max(4, englishCount * 0.12)) return false;

  return true;
}

function extractMvpExampleSentencesFromText(pageOrText, words = []) {
  const lines = getMvpOcrSourceLines(pageOrText);
  const blocks = splitMvpOcrWordBlocks(lines);
  const targetWords = Array.isArray(words) ? words : [];
  const examples = [];
  const seen = new Set();

  const addExample = (sentence, word, translation = "") => {
    const safeSentence = cleanMvpOcrExampleText(sentence);
    if (!isCleanMvpExampleSentence(safeSentence, word.en)) return;

    const key = `${normalizeEnglishWord(word.en)}-${safeSentence.toLowerCase()}`;
    if (seen.has(key)) return;

    seen.add(key);
    examples.push({
      sentence: safeSentence,
      translation: cleanPdfText(translation),
    });
  };

  blocks.forEach((block) => {
    const matchedWords = targetWords.filter((word) => {
      if (!word?.en) return false;
      return isTargetWordFormInSentence(block.text, word.en);
    });

    if (!matchedWords.length) return;

    matchedWords.forEach((word) => {
      extractEnglishSentencesFromMvpBlock(block.text).forEach((sentence) => {
        addExample(sentence, word, findMvpTranslationBySentence(block.lines, sentence));
      });

      block.lines.forEach((line, lineIndex) => {
        if (!isTargetWordFormInSentence(line, word.en)) return;

        const firstLine = removeMvpLeadingHeadword(line, word.en);
        if (!firstLine) return;
        if (isMvpHardStopLine(firstLine) && !isTargetWordFormInSentence(firstLine, word.en)) return;

        const sentenceLines = [firstLine];

        for (let nextIndex = lineIndex + 1; nextIndex < Math.min(block.lines.length, lineIndex + 4); nextIndex += 1) {
          const nextLine = cleanPdfText(block.lines[nextIndex]);
          if (!nextLine) continue;
          if (isMvpHardStopLine(nextLine)) break;

          sentenceLines.push(nextLine);

          if (/[.!?]\s*$/.test(cleanMvpOcrExampleText(nextLine))) break;
        }

        const segment = cleanMvpOcrExampleText(sentenceLines.join(" "));
        const translation =
          findMvpTranslationAfterLine(block.lines, lineIndex) ||
          findMvpTranslationBySentence(block.lines, segment);

        extractEnglishSentencesFromMvpBlock(segment).forEach((sentence) => {
          addExample(sentence, word, translation || findMvpTranslationBySentence(block.lines, sentence));
        });
      });
    });
  });

  return examples;
}

function buildMvpExampleOnlyPages({ pages, words }) {
  return (Array.isArray(pages) ? pages : []).flatMap((page) => {
    const exampleItems = extractMvpExampleSentencesFromText(page, words);

    return exampleItems.map((item, index) => ({
      ...page,
      pageNo: page.pageNo,
      text: item.sentence,
      pdfText: item.sentence,
      visionText: "",
      rawLines: item.translation ? [item.sentence, item.translation] : [item.sentence],
      translation: item.translation || "",
      explanation: item.translation || "",
      sourceType: "pdf-text",
      recognitionEngine: page.recognitionEngine || "pdfjs-text-layer",
      mvpExampleOnly: true,
      mvpExampleIndex: index,
    }));
  });
}

function getVisionPromptBySourceMode(sourceMode) {
  if (sourceMode === "mvp") {
    return [
      "이 이미지는 MVP 단어장 페이지입니다.",
      "기출문제 PDF와 같은 방식으로 분석하세요.",
      "targetWords에 포함된 단어가 들어간 영어 문장을 찾으세요.",
      "영어 문장만 exampleSentence, targetSentence, contextText에 넣으세요.",
      "뜻, 품사, 동의어, 발음기호, 파생어, 한글 해석은 contextText에 넣지 마세요.",
      "한글 해석은 translation에만 넣으세요.",
      "한 단어에 영어 예문이 여러 개 있으면 최대 2개까지 candidates로 반환하세요.",
      "이미지에 실제로 보이는 문장만 반환하고 임의로 만들지 마세요.",
      "반환은 반드시 JSON만 사용하세요.",
    ].join("\n");
  }

  return [
    "이 이미지는 편입영어 기출문제 또는 지문 스캔본 페이지입니다.",
    "전달받은 targetWords 목록에 포함된 단어가 실제 지문에 등장하는지 찾으세요.",
    "등장한 단어마다 해당 단어가 포함된 문장과 앞뒤 문맥을 contextText로 반환하세요.",
    "targetSentence에는 해당 단어가 포함된 정확한 영어 문장 한 문장을 넣으세요.",
    "반드시 이미지에 실제로 보이는 원문 문장만 사용하고, 임의로 문장을 새로 만들지 마세요.",
    "반환은 반드시 JSON만 사용하세요.",
  ].join("\n");
}

function normalizeVisionItems(data, sourceMode = "exam", targetWords = []) {
  const rawItems =
    data?.items ||
    data?.candidates ||
    data?.results ||
    data?.entries ||
    data?.words ||
    [];

  return (Array.isArray(rawItems) ? rawItems : [])
    .map((item) => {
      const rawWord = item.word || item.en || item.term || item.vocabulary || item.answerWord || "";
      const rawText = [
        item.exampleSentence,
        item.targetSentence,
        item.example,
        item.sentence,
        item.contextText,
        item.context,
        item.originalText,
      ].filter(Boolean).join(" ");

      const matchedTargetWord =
        (targetWords || []).find((word) => normalizeEnglishWord(word.en) === normalizeEnglishWord(rawWord)) ||
        (targetWords || []).find((word) => isTargetWordFormInSentence(rawText, word.en));

      const word = rawWord || matchedTargetWord?.en || "";
      const meaning = item.meaning || item.ko || item.definition || item.koreanMeaning || matchedTargetWord?.ko || "";
      const exampleSentence = item.exampleSentence || item.example || item.sentence || "";
      const contextText = item.contextText || item.context || item.targetSentence || exampleSentence || item.originalText || "";
      const targetSentence = item.targetSentence || exampleSentence || item.sentence || contextText;
      const translation = item.translation || item.koTranslation || item.interpretation || item.korean || "";
      const confidence = item.confidence || item.confidenceLabel || item.certainty || "";
      const memo = item.memo || item.note || item.reason || "";

      return {
        ...item,
        word: String(word || "").trim(),
        meaning: String(meaning || "").trim(),
        exampleSentence: cleanPdfText(exampleSentence),
        contextText: cleanPdfText(contextText),
        targetSentence: cleanPdfText(targetSentence),
        translation: String(translation || "").trim(),
        confidence: String(confidence || "").trim(),
        memo: String(memo || "").trim(),
      };
    })
    .filter((item) => item.word || item.contextText || item.targetSentence || item.exampleSentence);
}

async function callVisionContextApi({ pageImage, sourceMode, targetWords, pdfFileName }) {
  const response = await fetch(VISION_CONTEXT_API_ENDPOINT, {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      sourceMode,
      pageNo: pageImage.pageNo,
      pdfFileName,
      imageDataUrl: pageImage.imageDataUrl,
      words: (targetWords || []).map((word) => ({
        no: word.no,
        dayNo: word.dayNo,
        en: word.en,
        ko: word.ko,
      })),
      targetWords: (targetWords || []).map((word) => ({
        no: word.no,
        dayNo: word.dayNo,
        en: word.en,
        ko: word.ko,
      })),
      prompt: getVisionPromptBySourceMode(sourceMode),
      expectedJsonShape: {
        candidates: [
          {
            word: "target word",
            meaning: "Korean meaning only",
            exampleSentence: "exact English example sentence containing the target word",
            contextText: "same as exampleSentence for MVP mode",
            targetSentence: "same as exampleSentence for MVP mode",
            translation: "Korean translation only",
            pageNo: pageImage.pageNo,
            confidence: "상 | 중 | 주의",
            memo: "short note",
          },
        ],
        fullText: "optional full recognized text",
      },
    }),
  });

  if (!response.ok) {
    const errorText = await response.text().catch(() => "");
    throw new Error(
      `Vision API 서버 요청 실패: ${response.status} ${response.statusText}${errorText ? ` / ${errorText.slice(0, 300)}` : ""}`
    );
  }

  const data = await response.json();

  return {
    ...data,
    items: normalizeVisionItems(data, sourceMode, targetWords),
  };
}

function buildPdfTextLayerData(textContent) {
  const items = (textContent.items || [])
    .map((item) => {
      const transform = item.transform || [];
      return {
        str: item.str || "",
        x: transform[4] || 0,
        y: transform[5] || 0,
        width: item.width || 0,
        height: Math.abs(transform[3] || item.height || 10),
      };
    })
    .filter((item) => String(item.str).trim());

  const textItems = items.map((item) => ({ ...item }));
  const sortedItems = [...items].sort((a, b) => {
    if (Math.abs(b.y - a.y) > 3) return b.y - a.y;
    return a.x - b.x;
  });

  const lines = [];
  let currentLine = [];
  let currentY = null;

  sortedItems.forEach((item) => {
    if (currentY === null || Math.abs(item.y - currentY) <= 3) {
      currentLine.push(item);
      currentY = currentY === null ? item.y : currentY;
    } else {
      currentLine.sort((a, b) => a.x - b.x);
      lines.push(currentLine.map((entry) => entry.str).join(" "));
      currentLine = [item];
      currentY = item.y;
    }
  });

  if (currentLine.length) {
    currentLine.sort((a, b) => a.x - b.x);
    lines.push(currentLine.map((entry) => entry.str).join(" "));
  }

  return {
    text: cleanPdfText(lines.join(" ")),
    rawLines: lines.map((line) => line.trim()).filter(Boolean),
    textItems,
  };
}

function getMatchedWordsInText(text, targetWords = []) {
  const source = String(text || "");
  return (Array.isArray(targetWords) ? targetWords : []).filter((word) => {
    if (!word?.en) return false;
    return isTargetWordFormInSentence(source, word.en);
  });
}

function getPdfTextQualityInfo(text, targetWords = []) {
  const safeText = cleanPdfText(text);
  const matchedWords = getMatchedWordsInText(safeText, targetWords);
  const sentenceCount = splitSentences(safeText).length;
  const weirdCharacterCount = getWeirdCharacterCount(safeText);
  const englishLetterCount = countEnglishLetters(safeText);
  const ocrNoiseScore = hasOcrNoise(safeText) ? weirdCharacterCount + 20 : weirdCharacterCount;

  return {
    textLength: safeText.length,
    sentenceCount,
    weirdCharacterCount,
    englishLetterCount,
    ocrNoiseScore,
    matchedWordCount: matchedWords.length,
    matchedWords: matchedWords.map((word) => word.en),
  };
}

async function extractTextPagesFromPdf(file, onProgress, options = {}) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const pages = [];
  const targetWords = options.targetWords || [];

  for (let pageNo = 1; pageNo <= pdf.numPages; pageNo += 1) {
    if (typeof onProgress === "function") {
      onProgress({ pageNo, total: pdf.numPages, phase: "text" });
    }

    const page = await pdf.getPage(pageNo);
    const viewport = page.getViewport({ scale: 1 });

    let pdfTextLayer = {
      text: "",
      rawLines: [],
      textItems: [],
    };

    try {
      const textContent = await page.getTextContent();
      pdfTextLayer = buildPdfTextLayerData(textContent);
    } catch (error) {
      pdfTextLayer = {
        text: "",
        rawLines: [],
        textItems: [],
      };
    }

    const qualityInfo = getPdfTextQualityInfo(pdfTextLayer.text, targetWords);

    pages.push({
      pageNo,
      text: pdfTextLayer.text || "",
      pdfText: pdfTextLayer.text || "",
      visionText: "",
      rawLines: pdfTextLayer.rawLines,
      textItems: pdfTextLayer.textItems,
      visionItems: [],
      viewportWidth: viewport.width,
      viewportHeight: viewport.height,
      sourceType: pdfTextLayer.text ? "pdf-text" : "empty-text-layer",
      recognitionEngine: pdfTextLayer.text ? "pdfjs-text-layer" : "",
      recognitionError: "",
      ...qualityInfo,
    });

    if (typeof onProgress === "function") {
      onProgress({ pageNo, total: pdf.numPages, phase: "done" });
    }
  }

  return pages;
}

async function renderPdfPageImageFromFile(file, pageNo, scale = VISION_FALLBACK_RENDER_SCALE) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const safePageNo = Math.max(1, Math.min(Number(pageNo) || 1, pdf.numPages));
  const page = await pdf.getPage(safePageNo);
  const pageImage = await renderPdfPageToImageData(page, scale);
  pageImage.pageNo = safePageNo;
  return pageImage;
}

function getCandidateWordKey(candidate) {
  return normalizeEnglishWord(candidate?.word || candidate?.answerWord || "");
}

function getMissingWords(targetWords, candidates) {
  const usedKeys = new Set(
    (Array.isArray(candidates) ? candidates : [])
      .filter((candidate) => candidate?.problemReady !== false)
      .map((candidate) => getCandidateWordKey(candidate))
      .filter(Boolean)
  );

  return (Array.isArray(targetWords) ? targetWords : []).filter((word) => {
    const key = normalizeEnglishWord(word.en);
    return key && !usedKeys.has(key);
  });
}

function isWeakPageForVision(page, missingWords = [], sourceMode = "exam") {
  const text = page?.pdfText || page?.text || "";
  const textLength = Number(page?.textLength ?? text.length) || 0;
  const sentenceCount = Number(page?.sentenceCount ?? splitSentences(text).length) || 0;
  const weirdCharacterCount = Number(page?.weirdCharacterCount ?? getWeirdCharacterCount(text)) || 0;
  const englishLetterCount = Number(page?.englishLetterCount ?? countEnglishLetters(text)) || 0;
  const ocrNoiseScore = Number(page?.ocrNoiseScore ?? (hasOcrNoise(text) ? weirdCharacterCount + 20 : weirdCharacterCount)) || 0;
  const hasMissingWordInText = getMatchedWordsInText(text, missingWords).length > 0;

  if (sourceMode === "mvp" && isMvpReviewPage(page)) return false;
  if (hasMissingWordInText) return true;
  if (textLength < (sourceMode === "mvp" ? 80 : 120)) return true;
  if (englishLetterCount < (sourceMode === "mvp" ? 35 : 70)) return true;
  if (sentenceCount < (sourceMode === "mvp" ? 1 : 2)) return true;
  if (weirdCharacterCount >= 8) return true;
  if (ocrNoiseScore >= 18) return true;
  if (sourceMode === "mvp" && (!Array.isArray(page.rawLines) || page.rawLines.length < 5)) return true;
  if (sourceMode === "mvp" && hasOcrNoise(text)) return true;

  return false;
}

function findPagesForVision({ pages, targetWords, sourceMode, maxPages = VISION_FALLBACK_MAX_PAGES }) {
  const safePages = (Array.isArray(pages) ? pages : []).filter((page) => {
    if (!page?.pageNo) return false;
    if (sourceMode === "mvp" && isMvpReviewPage(page)) return false;
    return true;
  });

  if (!safePages.length) return [];

  if (sourceMode === "mvp") {
    return safePages.sort((a, b) => a.pageNo - b.pageNo);
  }

  const pageByNo = new Map(safePages.map((page) => [Number(page.pageNo), page]));
  const scored = safePages
    .map((page) => {
      const text = page?.pdfText || page?.text || page?.visionText || "";
      const matchedCount = getMatchedWordsInText(text, targetWords).length;
      const weakBonus = isWeakPageForVision(page, targetWords, sourceMode) ? 0.3 : 0;

      return {
        page,
        score: matchedCount * 10 + weakBonus,
      };
    })
    .filter((item) => item.score > 0)
    .sort((a, b) => b.score - a.score || a.page.pageNo - b.page.pageNo);

  const selected = [];
  const seen = new Set();

  const addPage = (pageNo) => {
    const page = pageByNo.get(Number(pageNo));
    if (!page || seen.has(page.pageNo)) return;
    seen.add(page.pageNo);
    selected.push(page);
  };

  scored.forEach(({ page }) => {
    for (let offset = -VISION_PAGE_NEIGHBOR_SPAN; offset <= VISION_PAGE_NEIGHBOR_SPAN; offset += 1) {
      addPage(Number(page.pageNo) + offset);
    }
  });

  if (!selected.length) {
    safePages.slice(0, maxPages).forEach((page) => addPage(page.pageNo));
  }

  return selected
    .sort((a, b) => a.pageNo - b.pageNo)
    .slice(0, maxPages);
}

function findWeakPagesForVision({ pages, missingWords, sourceMode }) {
  return findPagesForVision({
    pages,
    targetWords: missingWords,
    sourceMode,
    maxPages: VISION_FALLBACK_MAX_PAGES,
  });
}

function findPagesForOcrAssist({ pages, missingWords, sourceMode }) {
  return (Array.isArray(pages) ? pages : [])
    .filter((page) => {
      if (!page?.pageNo) return false;
      if (sourceMode === "mvp" && isMvpReviewPage(page)) return false;
      if (!missingWords?.length) return true;
      return getMatchedWordsInText(page?.pdfText || page?.text || "", missingWords).length > 0 || isWeakPageForVision(page, missingWords, sourceMode);
    })
    .sort((a, b) => a.pageNo - b.pageNo);
}

function getCandidateDedupeKey(candidate) {
  const wordKey = normalizeEnglishWord(candidate?.word || candidate?.answerWord || "");
  const contextKey = cleanPdfText(candidate?.blankQuestion || candidate?.exampleSentence || candidate?.targetSentence || candidate?.contextText || "").slice(0, 140).toLowerCase();
  return `${wordKey}-${candidate?.pageNo || ""}-${contextKey}`;
}

function mergeAndDedupeCandidates(textCandidates = [], visionCandidates = []) {
  const merged = new Map();

  [...textCandidates, ...visionCandidates].forEach((candidate) => {
    if (!candidate) return;
    const key = getCandidateDedupeKey(candidate);
    const current = merged.get(key);

    if (!current || Number(candidate.score || 0) > Number(current.score || 0)) {
      merged.set(key, candidate);
    }
  });

  return [...merged.values()].sort((a, b) => a.no - b.no || b.score - a.score || a.pageNo - b.pageNo);
}

async function extractCandidatesWithVisionApi({
  sourcePdfFile,
  sourceMode,
  pages,
  words,
  dayWords,
  allWords,
  pdfFileName,
  difficulty,
  minConfidence,
  onProgress,
}) {
  const targetPages = Array.isArray(pages) ? pages : [];
  if (!sourcePdfFile || !targetPages.length || !words?.length) return [];

  const visionPages = [];

  for (let index = 0; index < targetPages.length; index += 1) {
    const basePage = targetPages[index];
    const pageNo = Number(basePage.pageNo) || index + 1;

    if (typeof onProgress === "function") {
      onProgress({ pageNo, total: targetPages.length, phase: "render", index: index + 1 });
    }

    const pageImage = await renderPdfPageImageFromFile(sourcePdfFile, pageNo, VISION_FALLBACK_RENDER_SCALE);

    if (typeof onProgress === "function") {
      onProgress({ pageNo, total: targetPages.length, phase: "vision", index: index + 1 });
    }

    let visionResult = {
      text: "",
      fullText: "",
      items: [],
      error: "",
    };

    try {
      visionResult = await callVisionContextApi({
        pageImage,
        sourceMode,
        targetWords: words,
        pdfFileName,
      });
    } catch (error) {
      visionResult = {
        text: "",
        fullText: "",
        items: [],
        error: error.message || "Vision API 분석 실패",
      };
    }

    const visionText =
      visionResult.fullText ||
      visionResult.text ||
      visionResult.ocrText ||
      (visionResult.items || [])
        .map((item) => [item.word, item.meaning, item.exampleSentence, item.contextText, item.translation].filter(Boolean).join(" "))
        .join(" ");

    visionPages.push({
      ...basePage,
      imageDataUrl: pageImage.imageDataUrl,
      width: pageImage.width,
      height: pageImage.height,
      viewportWidth: pageImage.viewportWidth,
      viewportHeight: pageImage.viewportHeight,
      renderScale: pageImage.renderScale,
      text: cleanPdfText(visionText || basePage.text || ""),
      visionText: cleanPdfText(visionText || ""),
      rawLines: getOcrRawLines(visionText || basePage.text || ""),
      visionItems: visionResult.items || [],
      sourceType: visionText ? "vision-api" : basePage.sourceType || "pdf-text",
      recognitionEngine: visionText ? "server-vision-api" : basePage.recognitionEngine || "pdfjs-text-layer",
      recognitionError: visionResult.error || basePage.recognitionError || "",
    });

    if (typeof onProgress === "function") {
      onProgress({ pageNo, total: targetPages.length, phase: "done", index: index + 1 });
    }
  }

  return extractVisionCandidatesFromPages({
    words,
    dayWords,
    allWords,
    pages: visionPages,
    pdfFileName,
    difficulty,
    sourceMode,
    minConfidence,
    maxCandidatesPerWord: sourceMode === "mvp" ? 2 : 3,
  });
}

function createCandidateFromContext({
  word,
  page,
  contextText,
  targetSentence,
  exampleSentence = "",
  translation = "",
  sourceMode = "exam",
  sourceFileName,
  sourceLabel,
  dayWords,
  allWords,
  difficulty,
  scoreBoost = 0,
  extraMemo = "",
}) {
  const isMvp = sourceMode === "mvp";
  const safeContextText = cleanPdfText(contextText);
  const contextSentences = splitSentences(safeContextText);
  const safeTargetSentence = targetSentence || findTargetSentence(contextSentences, word.en);
  const safeExampleSentence = exampleSentence || safeTargetSentence;
  const quality = getContextQuality(safeContextText, word.en);
  const optionResult = buildOptions(word, dayWords, allWords, difficulty);
  const mvpProblemReady = !isMvp || Boolean(
    safeTargetSentence &&
    isTargetWordFormInSentence(safeTargetSentence, word.en) &&
    countKoreanLetters(safeTargetSentence) === 0 &&
    !isMvpReviewPage(safeTargetSentence)
  );

  return {
    id: makeId(`${sourceMode}-${word.no}-${page.pageNo}`),
    selected: false,
    excluded: false,
    problemReady: mvpProblemReady,
    sourceMode,
    sourceType: sourceMode === "mvp" ? "MVP 단어장 PDF" : "기출문제 PDF",
    dayNo: word.dayNo,
    no: word.no,
    word: word.en,
    meaning: word.ko,
    sourceFile: sourceFileName,
    sourceLabel: sourceLabel || sourceFileName.replace(/\.pdf$/i, ""),
    sourceExamName: page.sourceExamName || "",
    pageNo: page.pageNo,
    recognitionSource: page.sourceType || "image",
    recognitionEngine: page.recognitionEngine || "",
    visionText: page.visionText || "",
    highlightBoxes: getTextMatchBoxes(page, word.en),
    exampleSentence: safeExampleSentence,
    contextText: safeContextText,
    translation,
    contextSentences,
    blankContext: blankTargetWordWithForms(safeContextText, word.en),
    blankQuestion: blankTargetWordWithForms(safeTargetSentence || safeContextText, word.en),
    options: optionResult.options.map((item) => item.en),
    optionMeanings: optionResult.options.map((item) => item.ko),
    answerIndex: optionResult.answerIndex,
    answerWord: word.en,
    answerMeaning: word.ko,
    confidence: quality.confidence,
    score: quality.score + scoreBoost,
    sentenceCount: quality.sentenceCount,
    contextLength: quality.length,
    weirdCharacterCount: quality.weird,
    memo: [
      extraMemo,
      isMvp && !mvpProblemReady ? "예문 확인 필요" : "",
      page.sourceType === "vision-api" ? "서버 Vision API 우선 추출" : "",
      page.sourceType === "pdf-text" ? "PDF OCR 텍스트 보조 추출" : "",
      page.recognitionError ? `인식 참고: ${page.recognitionError}` : "",
    ].filter(Boolean).join(" · "),
  };
}

function getVisionConfidenceLabel(value) {
  const text = String(value || "").trim();
  if (["최상", "상", "중", "주의"].includes(text)) return text;
  const numeric = Number(text);
  if (Number.isFinite(numeric)) {
    if (numeric >= 90) return "최상";
    if (numeric >= 75) return "상";
    if (numeric >= 55) return "중";
  }
  return "상";
}

function findMatchingWordForVisionItem(item, words) {
  const itemWordKey = normalizeEnglishWord(item.word);
  const sourceText = [
    item.exampleSentence,
    item.targetSentence,
    item.sentence,
    item.example,
    item.contextText,
  ].filter(Boolean).join(" ");

  if (itemWordKey) {
    const exact = (words || []).find((word) => normalizeEnglishWord(word.en) === itemWordKey);
    if (exact) return exact;
  }

  return (words || []).find((word) => isTargetWordFormInSentence(sourceText, word.en));
}

function extractVisionCandidatesFromPages({
  words,
  dayWords,
  allWords,
  pages,
  pdfFileName,
  difficulty,
  sourceMode,
  minConfidence,
  maxCandidatesPerWord = 3,
}) {
  if (sourceMode === "mvp") {
    const normalizedPages = buildMvpExampleOnlyPages({
      pages,
      words,
    });

    return extractCandidatesFromPages({
      words,
      dayWords,
      allWords,
      pages: normalizedPages,
      pdfFileName,
      difficulty,
      minConfidence,
      maxCandidatesPerWord: 2,
      sourceMode: "mvp",
    });
  }

  const candidates = [];
  const minScore = getMinScoreByConfidence(minConfidence);
  const grouped = new Map();

  pages.forEach((page) => {
    const visionItems = Array.isArray(page.visionItems) ? page.visionItems : [];

    visionItems.forEach((item) => {
      const matchedWord = findMatchingWordForVisionItem(item, words);
      if (!matchedWord) return;

      const contextText = cleanPdfText(item.contextText || item.targetSentence || item.exampleSentence || "");
      const targetSentence = cleanPdfText(item.targetSentence || item.exampleSentence || contextText);

      if (!contextText || !targetSentence) return;
      if (!isTargetWordFormInSentence(contextText, matchedWord.en) && !isTargetWordFormInSentence(targetSentence, matchedWord.en)) return;

      const candidate = createCandidateFromContext({
        word: matchedWord,
        page,
        contextText,
        targetSentence,
        exampleSentence: targetSentence,
        translation: item.translation || "",
        sourceMode,
        sourceFileName: pdfFileName,
        sourceLabel: pdfFileName.replace(/\.pdf$/i, ""),
        dayWords,
        allWords,
        difficulty,
        scoreBoost: 18,
        extraMemo: [
          "기출 Vision API 문맥 추출",
          item.memo || "",
        ].filter(Boolean).join(" · "),
      });

      candidate.confidence = getVisionConfidenceLabel(item.confidence || candidate.confidence);
      candidate.score = Math.max(candidate.score, minScore + 5);

      const key = `${candidate.no}-${candidate.pageNo}`;
      if (!grouped.has(key)) grouped.set(key, []);
      grouped.get(key).push(candidate);
    });
  });

  grouped.forEach((items) => {
    items
      .sort((a, b) => b.score - a.score || a.pageNo - b.pageNo)
      .slice(0, maxCandidatesPerWord)
      .forEach((item) => candidates.push(item));
  });

  return candidates.sort((a, b) => a.no - b.no || b.score - a.score || a.pageNo - b.pageNo);
}
function extractCandidatesFromPages({
  words,
  dayWords,
  allWords,
  pages,
  pdfFileName,
  difficulty,
  minConfidence,
  maxCandidatesPerWord = 3,
  sourceMode = "exam",
}) {
  const candidates = [];
  const minScore = getMinScoreByConfidence(minConfidence);
  const isMvp = sourceMode === "mvp";

  words.forEach((word) => {
    const wordCandidates = [];

    pages.forEach((page) => {
      const sourceText = cleanPdfText(page.text || page.visionText || page.pdfText || "");
      if (!isTargetWordFormInSentence(sourceText, word.en)) return;

      const sentences = splitSentences(sourceText);

      sentences.forEach((sentence, sentenceIndex) => {
        const safeSentence = isMvp ? cleanMvpOcrExampleText(sentence) : cleanPdfText(sentence);

        if (!isTargetWordFormInSentence(safeSentence, word.en)) return;
        if (isMvp && !isCleanMvpExampleSentence(safeSentence, word.en)) return;

        const start = Math.max(0, sentenceIndex - 2);
        const end = Math.min(sentences.length, sentenceIndex + 3);
        const contextSentences = sentences.slice(start, end);

        const contextText = isMvp
          ? safeSentence
          : cleanPdfText(contextSentences.join(" "));

        const quality = getContextQuality(contextText, word.en);

        if (quality.score < minScore) return;
        if (!quality.hasTarget) return;

        wordCandidates.push(
          createCandidateFromContext({
            word,
            page: {
              ...page,
              text: sourceText,
              sourceType: isMvp ? "pdf-text" : page.sourceType,
            },
            contextText,
            targetSentence: safeSentence,
            exampleSentence: safeSentence,
            sourceMode,
            sourceFileName: pdfFileName,
            sourceLabel: isMvp ? "MVP 단어장 PDF" : pdfFileName.replace(/\.pdf$/i, ""),
            translation: isMvp ? page.translation || "" : "",
            dayWords,
            allWords,
            difficulty,
            scoreBoost: isMvp ? 10 : 0,
            extraMemo: isMvp ? "MVP OCR 예문 문장만 추출" : "",
          })
        );
      });
    });

    wordCandidates
      .sort((a, b) => b.score - a.score || a.pageNo - b.pageNo)
      .slice(0, maxCandidatesPerWord)
      .forEach((item) => candidates.push(item));
  });

  return candidates.sort((a, b) => a.no - b.no || b.score - a.score || a.pageNo - b.pageNo);
}
function findMvpTranslation(lines, sentenceIndex, exampleSentence = "") {
  const rawLines = Array.isArray(lines) ? lines : [];

  for (let i = Math.max(0, Number(sentenceIndex) + 1); i < Math.min(rawLines.length, Number(sentenceIndex) + 5); i += 1) {
    const line = cleanPdfText(rawLines[i] || "");
    if (!line) continue;
    if (countKoreanLetters(line) >= 6 && countEnglishLetters(line) < countKoreanLetters(line) * 1.4) {
      return line;
    }
  }

  return "";
}

function extractMvpCandidatesFromPages({
  words,
  dayWords,
  allWords,
  pages,
  pdfFileName,
  difficulty,
  minConfidence,
  maxCandidatesPerWord = 2,
}) {
  const candidates = [];
  const minScore = getMinScoreByConfidence(minConfidence);

  words.forEach((word) => {
    const wordCandidates = [];

    pages.forEach((page) => {
      if (isMvpReviewPage(page)) return;

      const rawLines = Array.isArray(page.rawLines) ? page.rawLines : [];
      const sourceText = cleanPdfText(page.visionText || page.text || page.pdfText || rawLines.join(" "));

      if (!sourceText) return;
      if (!isTargetWordFormInSentence(sourceText, word.en)) return;

      const sentences = splitSentences(sourceText);

      sentences.forEach((sentence) => {
        const safeSentence = cleanPdfText(sentence);

        if (!safeSentence) return;
        if (safeSentence.length < 20) return;
        if (countKoreanLetters(safeSentence) > 0) return;
        if (!isTargetWordFormInSentence(safeSentence, word.en)) return;
        if (isMvpReviewPage(safeSentence)) return;

        const quality = getContextQuality(safeSentence, word.en);

        if (quality.score < minScore) return;
        if (!quality.hasTarget) return;

        const translation = findMvpTranslationBySentence(rawLines, safeSentence);

        wordCandidates.push(
          createCandidateFromContext({
            word,
            page,
            contextText: safeSentence,
            targetSentence: safeSentence,
            exampleSentence: safeSentence,
            translation,
            sourceMode: "mvp",
            sourceFileName: pdfFileName,
            sourceLabel: "MVP 단어장 PDF",
            dayWords,
            allWords,
            difficulty,
            scoreBoost: 10,
            extraMemo: translation ? "MVP 기출 방식 문장 추출" : "MVP 기출 방식 문장 추출 · 해석 수동 확인 필요",
          })
        );
      });
    });

    const uniqueCandidates = [];
    const seen = new Set();

    wordCandidates
      .sort((a, b) => b.score - a.score || a.pageNo - b.pageNo)
      .forEach((item) => {
        const key = `${item.no}-${item.pageNo}-${cleanPdfText(item.blankQuestion || item.exampleSentence || item.contextText).slice(0, 100)}`;
        if (seen.has(key)) return;
        seen.add(key);
        uniqueCandidates.push(item);
      });

    uniqueCandidates
      .slice(0, maxCandidatesPerWord)
      .forEach((item) => candidates.push(item));
  });

  return candidates.sort((a, b) => a.no - b.no || b.score - a.score || a.pageNo - b.pageNo);
}

// 딜레이 수정: 보기(오답)는 후보마다 한 번만 만들어 저장 (같은 후보·난이도·단어장이면 다시 쓰기)
// 단어장(allWords)이 바뀌면 새로 · "쉬움"은 선택한 DAY 단어(dayWords)에서 고르므로 DAY가 바뀌면 새로
const OPTION_CACHE = new WeakMap();

function getCachedOptions(candidate, word, dayWords, allWords, difficulty = "normal") {
  const fullWords = Array.isArray(allWords) && allWords.length ? allWords : dayWords;
  const scope = difficulty === "easy" ? dayWords : fullWords;

  if (!scope || typeof scope !== "object") return buildOptions(word, dayWords, allWords, difficulty);

  let cache = OPTION_CACHE.get(scope);
  if (!cache) {
    cache = new Map();
    OPTION_CACHE.set(scope, cache);
  }

  const key = `${difficulty}|${candidate?.id || ""}|${normalizeEnglishWord(word.en)}`;
  if (!cache.has(key)) cache.set(key, buildOptions(word, dayWords, allWords, difficulty));
  return cache.get(key);
}

function normalizeCandidateQuestion(candidate, dayWords, allWords, difficulty = "normal") {
  if (!candidate) return null;

  const word = {
    no: candidate.no,
    en: candidate.word || candidate.answerWord,
    ko: candidate.meaning || candidate.answerMeaning,
    dayNo: candidate.dayNo,
  };

  const isMvp = candidate.sourceMode === "mvp";
  const rawContextText = cleanPdfText(candidate.contextText || candidate.targetSentence || candidate.exampleSentence || candidate.blankContext || candidate.blankQuestion || "");
  const contextText = rawContextText;
  const sentences = splitSentences(contextText);
  const targetSentence = findTargetSentence(sentences, word.en);

  let nextOptions = Array.isArray(candidate.options) ? candidate.options.filter(Boolean).slice(0, 4) : [];
  let nextAnswerIndex = Number.isInteger(candidate.answerIndex) ? candidate.answerIndex : -1;

  if (!nextOptions.length || nextOptions.length < 4) {
    // 딜레이 수정: 저장된 보기가 없을 때만 만들고, 만든 보기는 저장해서 다시 사용
    const optionResult = getCachedOptions(candidate, word, dayWords, allWords, difficulty);
    nextOptions = optionResult.options.map((item) => item.en);
    nextAnswerIndex = optionResult.answerIndex;
  }

  const answerKey = normalizeEnglishWord(word.en);
  const matchedIndex = nextOptions.findIndex((option) => normalizeEnglishWord(option) === answerKey);
  if (matchedIndex >= 0) nextAnswerIndex = matchedIndex;

  if (matchedIndex < 0 && nextOptions.length) {
    nextOptions[0] = word.en;
    nextAnswerIndex = 0;
  }

  const blankContext = contextText
    ? blankTargetWordWithForms(contextText, word.en)
    : "";

  const blankQuestion = candidate.blankQuestion && String(candidate.blankQuestion).includes("______")
    ? candidate.blankQuestion
    : blankTargetWordWithForms(targetSentence || contextText, word.en);

  const restoredBlankText = blankQuestion.replace(/______/g, word.en);
  const hasForbiddenMvpText = isMvp && (
    countKoreanLetters(restoredBlankText) > 0 ||
    isMvpReviewPage(restoredBlankText)
  );

  const problemReady = Boolean(
    contextText &&
    blankQuestion &&
    blankQuestion.includes("______") &&
    !hasForbiddenMvpText &&
    Array.isArray(nextOptions) &&
    nextOptions.length >= 4 &&
    nextAnswerIndex >= 0
  );

  return {
    ...candidate,
    exampleSentence: candidate.exampleSentence || targetSentence,
    contextText,
    targetSentence,
    blankContext,
    blankQuestion,
    options: nextOptions.slice(0, 4),
    answerIndex: nextAnswerIndex >= 0 ? nextAnswerIndex : 0,
    answerWord: candidate.answerWord || word.en,
    answerMeaning: candidate.answerMeaning || word.ko,
    problemReady,
    memo: problemReady ? candidate.memo || "" : candidate.memo || "문제화 불가: MVP 예문/빈칸/보기 데이터 확인 필요",
  };
}

function getQuestionBodyText(candidate) {
  const word = candidate?.word || candidate?.answerWord || "";
  const isMvp = candidate?.sourceMode === "mvp";
  const blankQuestion = String(candidate?.blankQuestion || "").trim();
  const blankContext = String(candidate?.blankContext || "").trim();
  const contextText = String(candidate?.contextText || "").trim();

  if (isMvp) {
    const restoredBlankQuestion = blankQuestion.replace(/______/g, word);

    if (
      blankQuestion.includes("______") &&
      countKoreanLetters(restoredBlankQuestion) === 0 &&
      !isMvpReviewPage(restoredBlankQuestion)
    ) {
      return blankQuestion;
    }

    const autoBlank = blankTargetWordWithForms(contextText, word);
    const restoredAutoBlank = autoBlank.replace(/______/g, word);

    if (
      autoBlank.includes("______") &&
      countKoreanLetters(restoredAutoBlank) === 0 &&
      !isMvpReviewPage(restoredAutoBlank)
    ) {
      return autoBlank;
    }

    return "";
  }

  if (blankQuestion.includes("______")) return blankQuestion;
  if (blankContext.includes("______")) return blankContext;

  const autoBlank = blankTargetWordWithForms(contextText, word);
  if (autoBlank.includes("______")) return autoBlank;

  return "";
}

function getProblemStatus(candidate) {
  if (!candidate) return { ready: false, label: "후보 없음" };

  const word = candidate.word || candidate.answerWord;
  const meaning = candidate.meaning || candidate.answerMeaning;
  const bodyText = getQuestionBodyText(candidate);
  const options = Array.isArray(candidate.options) ? candidate.options.filter(Boolean) : [];
  const answerIndex = Number(candidate.answerIndex);
  const answerKey = normalizeEnglishWord(candidate.answerWord || candidate.word);
  const hasAnswerOption = options.some((option) => normalizeEnglishWord(option) === answerKey);

  if (!word) return { ready: false, label: "단어 없음" };
  if (!meaning) return { ready: false, label: "뜻 없음" };
  if (!candidate.contextText && !candidate.blankContext && !candidate.blankQuestion && !candidate.exampleSentence) return { ready: false, label: "원문 문맥 없음" };
  if (!bodyText || !bodyText.includes("______")) return { ready: false, label: candidate.sourceMode === "mvp" ? "MVP 예문 확인 필요" : "빈칸 생성 필요" };
  if (candidate.sourceMode === "mvp" && countKoreanLetters(bodyText.replace(/______/g, word)) > 0) return { ready: false, label: "한글 포함 문장" };
  if (options.length < 4) return { ready: false, label: "보기 부족" };
  if (!Number.isInteger(answerIndex) || answerIndex < 0) return { ready: false, label: "정답 번호 없음" };
  if (!hasAnswerOption) return { ready: false, label: "정답 보기 불일치" };

  return { ready: true, label: "문제화 가능" };
}

function getPrintableCandidates(candidates, dayWords, allWords, difficulty) {
  return candidates
    .filter((item) => item.selected && !item.excluded)
    .map((item) => normalizeCandidateQuestion(item, dayWords, allWords, difficulty))
    .map((item) => {
      const status = getProblemStatus(item);
      return {
        ...item,
        problemReady: status.ready,
        problemStatusLabel: status.label,
      };
    })
    .filter((item) => item?.problemReady);
}

function getLimitedPrintableCandidates(candidates, settings) {
  const printable = Array.isArray(candidates) ? candidates : [];
  if ((settings?.questionCountMode || "all") === "all") return printable;

  const limit = Math.max(1, Number(settings?.questionCount) || 10);
  return printable.slice(0, limit);
}

function getStableWordBankSortValue(value) {
  const text = String(value || "");
  let hash = 0;

  for (let index = 0; index < text.length; index += 1) {
    hash = (hash * 31 + text.charCodeAt(index)) % 1000003;
  }

  return hash;
}

function buildWordBankOptionsFromCandidates(candidates) {
  const seen = new Set();
  const options = [];

  (Array.isArray(candidates) ? candidates : []).forEach((candidate) => {
    const answerWord = String(candidate?.answerWord || candidate?.word || "").trim();
    const key = normalizeEnglishWord(answerWord);

    if (!answerWord || !key || seen.has(key)) return;

    seen.add(key);
    options.push(answerWord);
  });

  return options.sort((a, b) => {
    return getStableWordBankSortValue(`${a}-${options.length}`) - getStableWordBankSortValue(`${b}-${options.length}`);
  });
}

function getWordBankAnswerIndex(candidate, wordBankOptions = []) {
  const answerKey = normalizeEnglishWord(candidate?.answerWord || candidate?.word);

  return (Array.isArray(wordBankOptions) ? wordBankOptions : []).findIndex((option) => {
    return normalizeEnglishWord(option) === answerKey;
  });
}

function getWordBankAnswerNumber(candidate, wordBankOptions = []) {
  const answerIndex = getWordBankAnswerIndex(candidate, wordBankOptions);

  return answerIndex >= 0 ? toCircleNumber(answerIndex + 1) : "";
}

function getWordBankGuideText() {
  return "* 빈칸에 알맞은 단어를 보기에서 골라 쓰세요.";
}

function createWordBankOptionsBox(wordBankOptions = [], settings = {}, mode = "question") {
  const fontSize = mode === "answer"
    ? Math.max(8, Number(settings.answerFontSize || 9.5) - 0.2)
    : Math.max(7.8, Number(settings.questionFontSize || 8.2) - 0.2);

  const box = createEl("div", {
    marginBottom: mode === "answer" ? "10px" : "8px",
    padding: "8px 9px",
    border: "1px solid #bfdbfe",
    borderRadius: "10px",
    backgroundColor: "#eff6ff",
    breakInside: "avoid",
    pageBreakInside: "avoid",
  });

  const grid = createEl("div", {
    display: "grid",
    gridTemplateColumns: "repeat(5, minmax(0, 1fr))",
    gap: "4px 8px",
    fontSize: `${fontSize}px`,
    lineHeight: "1.25",
    fontWeight: "900",
    color: "#1e3a8a",
  });

  (Array.isArray(wordBankOptions) ? wordBankOptions : []).forEach((word, index) => {
    grid.appendChild(createEl("div", {
      minWidth: "0",
      overflow: "hidden",
      textOverflow: "ellipsis",
      whiteSpace: "nowrap",
    }, `${toCircleNumber(index + 1)} ${word}`));
  });

  box.appendChild(grid);

  return box;
}

function getReplacementWrongWord(candidate) {
  const answerWord = candidate?.answerWord || candidate?.word || "";
  const excludedKeys = new Set(
    [
      answerWord,
      candidate?.word,
      ...(Array.isArray(candidate?.options) ? candidate.options : []),
    ]
      .map((word) => normalizeEnglishWord(word))
      .filter(Boolean)
  );

  const replacementFallbackWords = [
    ...(Array.isArray(SAMPLE_FALLBACK_WORDS) ? SAMPLE_FALLBACK_WORDS.map((item) => item.en) : []),
    "rigid",
    "obscure",
    "hostile",
    "partial",
    "fragile",
    "trivial",
    "vague",
    "fluent",
    "neutral",
    "severe",
    "subtle",
    "remote",
    "passive",
    "urgent",
    "minor",
    "formal",
    "latent",
    "random",
    "literal",
    "hostile",
  ];

  const seen = new Set();

  const candidates = replacementFallbackWords
    .map((word) => String(word || "").trim())
    .filter((word) => {
      const key = normalizeEnglishWord(word);
      if (!key || excludedKeys.has(key) || seen.has(key)) return false;
      seen.add(key);
      return true;
    })
    .map((word) => ({
      word,
      score: getSpellingSimilarityScore(answerWord, word, "hard"),
    }))
    .sort((a, b) => b.score - a.score || a.word.localeCompare(b.word));

  return candidates[0]?.word || "";
}

function getReplacementGuideText() {
  return "밑줄 친 단어를 문맥상 가장 적절한 단어로 바꾸면?";
}

function buildReplacementQuestionParts(candidate) {
  const questionText = getQuestionBodyText(candidate);
  const wrongWord = getReplacementWrongWord(candidate);
  const blankMarker = "______";

  if (!questionText || !wrongWord || !questionText.includes(blankMarker)) {
    return {
      beforeText: questionText || "",
      underlinedWord: "",
      afterText: "",
    };
  }

  const blankIndex = questionText.indexOf(blankMarker);

  return {
    beforeText: questionText.slice(0, blankIndex),
    underlinedWord: wrongWord,
    afterText: questionText.slice(blankIndex + blankMarker.length),
  };
}

function appendReplacementQuestionParts(parent, parts) {
  parent.appendChild(document.createTextNode(parts?.beforeText || ""));

  if (parts?.underlinedWord) {
    parent.appendChild(createEl("span", {
      textDecorationLine: "underline",
      textDecorationThickness: "1.5px",
      textUnderlineOffset: "2px",
      fontWeight: "900",
      color: "#0f172a",
    }, parts.underlinedWord));
  }

  parent.appendChild(document.createTextNode(parts?.afterText || ""));
}

function ReplacementQuestionText({ candidate }) {
  const parts = buildReplacementQuestionParts(candidate);

  if (!parts.underlinedWord) {
    return <>{parts.beforeText}</>;
  }

  return (
    <>
      {parts.beforeText}
      <span className="font-black underline underline-offset-2 decoration-[1.5px]">{parts.underlinedWord}</span>
      {parts.afterText}
    </>
  );
}

function hasStoredExcelProblem(word) {
  return Boolean(
    cleanPdfText(word?.storedExample || "") ||
    cleanPdfText(word?.storedBlankQuestion || "")
  );
}

function getStoredExcelProblemKey({ no, word, example }) {
  return [
    Number(no) || "",
    normalizeEnglishWord(word),
    cleanPdfText(example || "").toLowerCase(),
  ].join("::");
}

function parseStoredAnswerText(answerText, fallbackWord, fallbackMeaning) {
  const text = cleanPdfText(answerText || "");
  if (!text) {
    return {
      answerWord: fallbackWord,
      answerMeaning: fallbackMeaning,
    };
  }

  const withoutCircle = text.replace(/^[①②③④⑤⑥⑦⑧⑨⑩]\s*/g, "").trim();
  const [rawWord, ...meaningParts] = withoutCircle.split("/");

  return {
    answerWord: cleanPdfText(rawWord || fallbackWord),
    answerMeaning: cleanPdfText(meaningParts.join("/").trim() || fallbackMeaning),
  };
}

function createCandidateFromStoredExcelWord({ word, dayWords, allWords, difficulty }) {
  if (!hasStoredExcelProblem(word)) return null;

  const answerInfo = parseStoredAnswerText(word.storedAnswer, word.en, word.ko);
  const contextText = cleanPdfText(word.storedExample || word.storedBlankQuestion || "");
  const blankQuestion = cleanPdfText(
    word.storedBlankQuestion || blankTargetWordWithForms(contextText, word.en)
  );

  if (!contextText || !blankQuestion) return null;

  const answerWord = {
    no: word.no,
    dayNo: word.dayNo,
    en: answerInfo.answerWord || word.en,
    ko: answerInfo.answerMeaning || word.ko,
  };

  const optionResult = buildOptions(answerWord, dayWords, allWords, difficulty);
  let options = optionResult.options.map((item) => item.en);
  let optionMeanings = optionResult.options.map((item) => item.ko);
  let answerIndex = options.findIndex((option) => normalizeEnglishWord(option) === normalizeEnglishWord(word.en));

  if (answerIndex < 0 && options.length) {
    options[0] = word.en;
    optionMeanings[0] = word.ko;
    answerIndex = 0;
  }

  return {
    id: makeId(`excel-bank-${word.no}-${word.rowIndex}`),
    selected: false,
    excluded: false,
    problemReady: true,
    sourceMode: "excel-bank",
    sourceType: "엑셀 문제은행",
    dayNo: word.dayNo,
    no: word.no,
    word: word.en,
    meaning: word.ko,
    sourceFile: "엑셀 문제은행",
    sourceLabel: "엑셀 문제은행",
    sourceExamName: word.sourceExamName || "",
    pageNo: word.storedPdfPage || "",
    recognitionSource: "excel-bank",
    recognitionEngine: "excel-saved-data",
    visionText: "",
    highlightBoxes: [],
    exampleSentence: contextText,
    contextText,
    targetSentence: contextText,
    translation: word.storedTranslation || "",
    contextSentences: splitSentences(contextText),
    blankContext: blankTargetWordWithForms(contextText, word.en),
    blankQuestion,
    options,
    optionMeanings,
    answerIndex: answerIndex >= 0 ? answerIndex : 0,
    answerWord: word.en,
    answerMeaning: word.ko,
    confidence: "검수완료",
    score: 999,
    sentenceCount: splitSentences(contextText).length,
    contextLength: contextText.length,
    weirdCharacterCount: 0,
    memo: "엑셀 문제은행 저장값",
  };
}

function createStoredExcelCandidatesFromWords({ words, dayWords, allWords, difficulty }) {
  return (Array.isArray(words) ? words : [])
    .filter((word) => hasStoredExcelProblem(word))
    .map((word) =>
      createCandidateFromStoredExcelWord({
        word,
        dayWords: Array.isArray(dayWords) && dayWords.length ? dayWords : allWords,
        allWords,
        difficulty,
      })
    )
    .filter(Boolean);
}

function filterWordsWithoutStoredProblems(targetWords, candidates) {
  const storedKeys = new Set(
    (Array.isArray(candidates) ? candidates : [])
      .filter((candidate) => candidate?.sourceMode === "excel-bank")
      .filter((candidate) => candidate?.problemReady !== false)
      .map((candidate) => `${Number(candidate.no) || ""}-${normalizeEnglishWord(candidate.word || candidate.answerWord)}`)
  );

  return (Array.isArray(targetWords) ? targetWords : []).filter((word) => {
    const key = `${Number(word.no) || ""}-${normalizeEnglishWord(word.en)}`;
    return !storedKeys.has(key);
  });
}

function getExcelBankRowFromWord(word, order = 0) {
  return {
    no: word.no || "",
    day: `day ${word.dayNo || parseDayNoFromExcelValue("", word.no)}`,
    word: word.en || "",
    meaning: word.ko || "",
    example: word.storedExample || "",
    translation: word.storedTranslation || "",
    pageNo: word.storedPdfPage || "",
    blankQuestion: word.storedBlankQuestion || "",
    answer: word.storedAnswer || "",
    sourceExamName: word.sourceExamName || "",
    order,
  };
}

function getExcelBankRowFromCandidate(candidate, order = 0) {
  const normalized = candidate || {};
  const answerWord = normalized.answerWord || normalized.word || "";
  const answerMeaning = normalized.answerMeaning || normalized.meaning || "";

  return {
    no: normalized.no || "",
    day: `day ${normalized.dayNo || parseDayNoFromExcelValue("", normalized.no)}`,
    word: normalized.word || answerWord || "",
    meaning: normalized.meaning || answerMeaning || "",
    example: normalized.contextText || normalized.exampleSentence || normalized.targetSentence || "",
    translation: normalized.translation || "",
    pageNo: normalized.pageNo || "",
    blankQuestion: normalized.blankQuestion || "",
    answer: `${answerWord} / ${answerMeaning}`.trim(),
    sourceExamName: normalized.sourceExamName || "",
    order,
  };
}

function getSheetCellAddress(rowIndex, columnIndex) {
  return XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
}

function getSheetCellValue(sheet, rowIndex, columnIndex) {
  if (!sheet || !Number.isInteger(rowIndex) || !Number.isInteger(columnIndex)) return "";
  return sheet[getSheetCellAddress(rowIndex, columnIndex)]?.v ?? "";
}

function isBlankExcelValue(value) {
  return cleanPdfText(value || "") === "";
}

function expandSheetRange(sheet, rowIndex, columnIndex) {
  const currentRange = sheet["!ref"]
    ? XLSX.utils.decode_range(sheet["!ref"])
    : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };

  currentRange.s.r = Math.min(currentRange.s.r, rowIndex);
  currentRange.s.c = Math.min(currentRange.s.c, columnIndex);
  currentRange.e.r = Math.max(currentRange.e.r, rowIndex);
  currentRange.e.c = Math.max(currentRange.e.c, columnIndex);

  sheet["!ref"] = XLSX.utils.encode_range(currentRange);
}

function setSheetCellValue(sheet, rowIndex, columnIndex, value) {
  if (!sheet || !Number.isInteger(rowIndex) || !Number.isInteger(columnIndex)) return;

  const safeValue = value ?? "";
  const address = getSheetCellAddress(rowIndex, columnIndex);

  sheet[address] = {
    t: typeof safeValue === "number" ? "n" : "s",
    v: safeValue,
  };

  expandSheetRange(sheet, rowIndex, columnIndex);
}

function setSheetCellValueIfBlank(sheet, rowIndex, columnIndex, value) {
  if (value === undefined || value === null || value === "") return;

  const currentValue = getSheetCellValue(sheet, rowIndex, columnIndex);

  if (!isBlankExcelValue(currentValue)) return;

  setSheetCellValue(sheet, rowIndex, columnIndex, value);
}

function getColumnIndexFromHeaderMap(headerMap, headerNames) {
  for (const name of headerNames) {
    const key = normalizeExcelHeader(name);
    if (headerMap.has(key)) return headerMap.get(key);
  }

  return -1;
}

function getNextExcelColumnIndex(sheet) {
  const range = sheet?.["!ref"]
    ? XLSX.utils.decode_range(sheet["!ref"])
    : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };

  return range.e.c + 1;
}

function ensureExcelColumn(sheet, headerRowIndex, headerMap, headerNames, fallbackIndex, headerText) {
  const foundIndex = getColumnIndexFromHeaderMap(headerMap, headerNames);

  if (foundIndex >= 0) return foundIndex;

  let columnIndex = -1;

  if (Number.isInteger(fallbackIndex)) {
    const fallbackHeaderValue = getSheetCellValue(sheet, headerRowIndex, fallbackIndex);

    if (isBlankExcelValue(fallbackHeaderValue)) {
      columnIndex = fallbackIndex;
    }
  }

  if (columnIndex < 0) {
    columnIndex = getNextExcelColumnIndex(sheet);
  }

  setSheetCellValue(sheet, headerRowIndex, columnIndex, headerText);
  headerMap.set(normalizeExcelHeader(headerText), columnIndex);

  return columnIndex;
}

function getExcelProblemColumnInfo(sheet) {
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
  const { headerRowIndex, headerMap } = getExcelHeaderInfo(rows);
  const safeHeaderRowIndex = headerRowIndex >= 0 ? headerRowIndex : 0;

  const columns = {
    no: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["번호", "No", "NO", "no"], 0, "번호"),
    day: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["DAY", "Day", "day"], 1, "DAY"),
    word: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["단어", "영어", "영단어", "word", "Word", "en"], 2, "단어"),
    meaning: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["뜻", "한국어", "의미", "meaning", "Meaning", "ko"], 3, "뜻"),
    example: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["예문", "추출 예문 / 기출 문맥", "추출예문", "기출문맥", "context", "example"], 4, "예문"),
    translation: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["해석", "예문 해석", "translation", "explanation"], 5, "해석"),
    pageNo: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["PDF 페이지", "PDF페이지", "페이지", "page", "pageNo"], 6, "PDF 페이지"),
    blankQuestion: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["빈칸 문제", "빈칸문제", "blankQuestion", "question"], 7, "빈칸 문제"),
    answer: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["정답", "answer"], 8, "정답"),
    sourceExamName: ensureExcelColumn(sheet, safeHeaderRowIndex, headerMap, ["출제 학교", "출제학교", "출제 학교/시험명", "시험명", "sourceExamName"], 9, "출제 학교"),
  };

  return {
    headerRowIndex: safeHeaderRowIndex,
    columns,
  };
}

function getExcelRowHasProblemValues(sheet, rowIndex, columns) {
  return Boolean(
    cleanPdfText(getSheetCellValue(sheet, rowIndex, columns.example) || "") ||
    cleanPdfText(getSheetCellValue(sheet, rowIndex, columns.translation) || "") ||
    cleanPdfText(getSheetCellValue(sheet, rowIndex, columns.pageNo) || "") ||
    cleanPdfText(getSheetCellValue(sheet, rowIndex, columns.blankQuestion) || "") ||
    cleanPdfText(getSheetCellValue(sheet, rowIndex, columns.answer) || "") ||
    cleanPdfText(getSheetCellValue(sheet, rowIndex, columns.sourceExamName) || "")
  );
}

function writeExcelProblemValuesPreservingExisting(sheet, rowIndex, columns, row) {
  setSheetCellValueIfBlank(sheet, rowIndex, columns.no, row.no);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.day, row.day);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.word, row.word);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.meaning, row.meaning);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.example, row.example);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.translation, row.translation);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.pageNo, row.pageNo);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.blankQuestion, row.blankQuestion);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.answer, row.answer);
  setSheetCellValueIfBlank(sheet, rowIndex, columns.sourceExamName, row.sourceExamName);
}

function appendExcelProblemRow(sheet, rowIndex, columns, row) {
  setSheetCellValue(sheet, rowIndex, columns.no, row.no);
  setSheetCellValue(sheet, rowIndex, columns.day, row.day);
  setSheetCellValue(sheet, rowIndex, columns.word, row.word);
  setSheetCellValue(sheet, rowIndex, columns.meaning, row.meaning);
  setSheetCellValue(sheet, rowIndex, columns.example, row.example);
  setSheetCellValue(sheet, rowIndex, columns.translation, row.translation);
  setSheetCellValue(sheet, rowIndex, columns.pageNo, row.pageNo);
  setSheetCellValue(sheet, rowIndex, columns.blankQuestion, row.blankQuestion);
  setSheetCellValue(sheet, rowIndex, columns.answer, row.answer);
  setSheetCellValue(sheet, rowIndex, columns.sourceExamName, row.sourceExamName);
}

function getNextAppendRowIndex(sheet) {
  const range = sheet?.["!ref"]
    ? XLSX.utils.decode_range(sheet["!ref"])
    : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };

  return range.e.r + 1;
}

function getExistingExcelProblemKeySet(words) {
  const keys = new Set();

  (Array.isArray(words) ? words : []).forEach((word) => {
    const example = cleanPdfText(word?.storedExample || word?.storedBlankQuestion || "");

    if (!example) return;

    keys.add(
      getStoredExcelProblemKey({
        no: word.no,
        word: word.en,
        example,
      })
    );
  });

  return keys;
}

function applyExcelColumnWidths(sheet, columns) {
  const existingCols = Array.isArray(sheet["!cols"]) ? [...sheet["!cols"]] : [];

  const widths = {
    no: 8,
    day: 10,
    word: 18,
    meaning: 34,
    example: 68,
    translation: 58,
    pageNo: 12,
    blankQuestion: 68,
    answer: 34,
    sourceExamName: 22,
  };

  Object.entries(widths).forEach(([key, width]) => {
    const columnIndex = columns[key];
    if (!Number.isInteger(columnIndex)) return;

    existingCols[columnIndex] = existingCols[columnIndex] || { wch: width };

    if (!existingCols[columnIndex].wch) {
      existingCols[columnIndex].wch = width;
    }
  });

  sheet["!cols"] = existingCols;
}

function saveCandidatesToExcel({ candidates, vocabWorkbook, vocabSheetName, vocabFile, words, dayWords, allWords, difficulty }) {
  const usedCandidates = getPrintableCandidates(candidates, dayWords, allWords, difficulty);

  if (!usedCandidates.length) {
    throw new Error("엑셀에 저장할 최종 검수 문제가 없습니다. 사용할 후보를 체크하고 문제화 가능한 상태로 수정해주세요.");
  }

  if (!vocabWorkbook || !vocabSheetName) {
    throw new Error("원본 엑셀 정보를 찾을 수 없습니다. 단어장을 다시 업로드해주세요.");
  }

  const workbook = cloneWorkbook(vocabWorkbook);

  if (!workbook.Sheets[vocabSheetName]) {
    throw new Error("원본 엑셀 시트를 찾을 수 없습니다.");
  }

  const sheet = workbook.Sheets[vocabSheetName];
  const { columns } = getExcelProblemColumnInfo(sheet);
  const existingProblemKeys = getExistingExcelProblemKeySet(words);
  let appendRowIndex = getNextAppendRowIndex(sheet);

  usedCandidates.forEach((candidate, index) => {
    const row = getExcelBankRowFromCandidate(candidate, index);
    const problemKey = getStoredExcelProblemKey({
      no: row.no,
      word: row.word,
      example: row.example || row.blankQuestion,
    });

    if (existingProblemKeys.has(problemKey)) {
      const matchedStoredWord = (Array.isArray(words) ? words : []).find((word) => {
        const storedExample = cleanPdfText(word?.storedExample || word?.storedBlankQuestion || "");
        const storedKey = getStoredExcelProblemKey({
          no: word.no,
          word: word.en,
          example: storedExample,
        });

        return storedKey === problemKey && Number.isInteger(word.rowIndex);
      });

      if (matchedStoredWord) {
        writeExcelProblemValuesPreservingExisting(sheet, matchedStoredWord.rowIndex, columns, row);
      }

      return;
    }

    const matchedWord = (Array.isArray(words) ? words : []).find((word) => {
      return (
        Number(word.no) === Number(row.no) &&
        normalizeEnglishWord(word.en) === normalizeEnglishWord(row.word)
      );
    });

    const targetRowIndex = Number.isInteger(matchedWord?.rowIndex) ? matchedWord.rowIndex : -1;
    const canUseOriginalRow =
      targetRowIndex >= 0 &&
      !getExcelRowHasProblemValues(sheet, targetRowIndex, columns);

    if (canUseOriginalRow) {
      writeExcelProblemValuesPreservingExisting(sheet, targetRowIndex, columns, row);
      existingProblemKeys.add(problemKey);
      return;
    }

    appendExcelProblemRow(sheet, appendRowIndex, columns, row);
    existingProblemKeys.add(problemKey);
    appendRowIndex += 1;
  });

  applyExcelColumnWidths(sheet, columns);

  const baseName = getSafeFileBaseName(vocabFile?.name, "MVP1");
  XLSX.writeFile(workbook, `${baseName}_누적문제은행.xlsx`);
}

// 딜레이 수정: 원문 미리보기 PDF는 한 번만 열어 두고 페이지만 그림 · 파일이 바뀌면 이전 문서를 닫아 메모리 비움
// 같은 페이지·같은 배율은 그린 그림을 기억해 두었다가 바로 보여 줌 (최근 40장까지)
const PDF_PREVIEW_CACHE = { file: null, doc: null, images: new Map() };
const PDF_PREVIEW_IMAGE_MAX = 40;

function getPreviewPdfDocument(file) {
  if (PDF_PREVIEW_CACHE.file === file && PDF_PREVIEW_CACHE.doc) return PDF_PREVIEW_CACHE.doc;

  const oldDoc = PDF_PREVIEW_CACHE.doc;
  const docPromise = (async () => {
    const buffer = await file.arrayBuffer();
    return pdfjsLib.getDocument({ data: buffer }).promise;
  })();

  PDF_PREVIEW_CACHE.file = file;
  PDF_PREVIEW_CACHE.doc = docPromise;
  PDF_PREVIEW_CACHE.images = new Map();

  docPromise.catch(() => {
    if (PDF_PREVIEW_CACHE.doc === docPromise) {
      PDF_PREVIEW_CACHE.file = null;
      PDF_PREVIEW_CACHE.doc = null;
    }
  });

  if (oldDoc) oldDoc.then((doc) => doc.destroy()).catch(() => {});

  return docPromise;
}

async function renderPdfPageToDataUrl(file, pageNo, scale = 1.25) {
  if (!file || !pageNo) return "";

  const pdf = await getPreviewPdfDocument(file);
  const safePageNo = Math.max(1, Math.min(Number(pageNo) || 1, pdf.numPages));
  const imageKey = `${safePageNo}|${scale}`;
  const images = PDF_PREVIEW_CACHE.file === file ? PDF_PREVIEW_CACHE.images : null;

  if (images && images.has(imageKey)) return images.get(imageKey);
  const page = await pdf.getPage(safePageNo);
  const viewport = page.getViewport({ scale });
  const canvas = document.createElement("canvas");
  const context = canvas.getContext("2d");

  canvas.width = viewport.width;
  canvas.height = viewport.height;

  await page.render({
    canvasContext: context,
    viewport,
  }).promise;

  const dataUrl = canvas.toDataURL("image/png");

  if (images && PDF_PREVIEW_CACHE.images === images) {
    images.set(imageKey, dataUrl);
    if (images.size > PDF_PREVIEW_IMAGE_MAX) images.delete(images.keys().next().value);
  }

  return dataUrl;
}

function truncateText(value, maxLength) {
  const text = String(value || "").trim();

  if (!maxLength || text.length <= maxLength) return text;

  return `${text.slice(0, maxLength).trim()}…`;
}

function createEl(tag, styles = {}, text) {
  const el = document.createElement(tag);
  Object.assign(el.style, styles);
  if (text !== undefined) el.appendChild(document.createTextNode(String(text ?? "")));
  return el;
}

function createExportHeader(settings, meta = {}, mode = "question") {
  const compact = mode === "question";

  const header = createEl("div", {
    backgroundColor: "#1e3a8a",
    color: "#ffffff",
    borderRadius: compact ? "10px" : "12px",
    padding: compact ? "8px 12px" : "11px 14px",
    marginBottom: compact ? "8px" : "10px",
    fontFamily: "Pretendard, Noto Sans KR, Malgun Gothic, Arial, sans-serif",
  });

  const title = createEl("div", {
    fontSize: mode === "answer" ? "21px" : "22px",
    lineHeight: "1.05",
    fontWeight: "900",
    letterSpacing: "-0.04em",
  }, mode === "answer" ? settings.answerTitle : settings.title);

  const subTitle = createEl("div", {
    marginTop: compact ? "3px" : "5px",
    color: "#dbeafe",
    fontSize: compact ? "8.5px" : "10px",
    fontWeight: "800",
    display: "flex",
    flexWrap: "wrap",
    gap: "6px",
  });

  const subItems = [];
  if (settings.showDate) subItems.push(getTodayKoreanString());
  if (settings.showDay && meta.dayLabel) subItems.push(meta.dayLabel);
  if (settings.showQuestionCount) subItems.push(`${meta.count || 0}문항`);
  if (meta.sourceLabel) subItems.push(meta.sourceLabel);

  subTitle.textContent = subItems.join(" · ");

  header.appendChild(title);
  header.appendChild(subTitle);

  return header;
}

function createQuestionPdfPage(pageItems, startIndex, settings, meta, wordBankOptions = []) {
  const isWordBank = settings?.questionOutputType === "wordBank";
  const isReplacement = settings?.questionOutputType === "replacement" || settings?.questionOutputType === "contextReplacement";

  const page = createEl("div", {
    width: "794px",
    minHeight: "1123px",
    boxSizing: "border-box",
    padding: settings.autoFit ? "18px 24px" : "22px 28px",
    backgroundColor: "#ffffff",
    color: "#0f172a",
    fontFamily: "Pretendard, Noto Sans KR, Malgun Gothic, Arial, sans-serif",
  });

  page.appendChild(createExportHeader(settings, meta, "question"));

  if (isWordBank) {
    page.appendChild(createEl("div", {
      marginBottom: "6px",
      color: "#1e3a8a",
      fontSize: `${Math.max(8.5, settings.questionFontSize)}px`,
      fontWeight: "900",
      lineHeight: "1.2",
    }, getWordBankGuideText()));

    page.appendChild(createWordBankOptionsBox(wordBankOptions, settings, "question"));
  }

  const content = createEl("div", {
    columnCount: "1",
    columnGap: "0",
  });

  pageItems.forEach((item, localIndex) => {
    const questionNo = startIndex + localIndex + 1;
    const questionBody = getQuestionBodyText(item);
    const replacementParts = isReplacement ? buildReplacementQuestionParts(item) : null;
    const hasReplacementWord = Boolean(replacementParts?.underlinedWord);
    const sourceExamShortLabel = getShortSourceExamLabel(item.sourceExamName);

    const block = createEl("section", {
      marginBottom: `${Math.max(3, settings.questionItemGap)}px`,
      padding: "7px 9px",
      border: "1px solid #cbd5e1",
      borderRadius: "10px",
      backgroundColor: "#ffffff",
      breakInside: "avoid",
      WebkitColumnBreakInside: "avoid",
      pageBreakInside: "avoid",
    });

    if (!isReplacement) {
      const metaLine = createEl("div", {
        marginBottom: "4px",
        display: "flex",
        alignItems: "center",
        justifyContent: "space-between",
        gap: "8px",
        color: "#1e3a8a",
        fontSize: `${Math.max(8, settings.questionFontSize - 0.2)}px`,
        fontWeight: "900",
        lineHeight: "1.15",
      });

      metaLine.appendChild(createEl("span", {
        minWidth: "0",
        overflow: "hidden",
        textOverflow: "ellipsis",
        whiteSpace: "nowrap",
      }, isWordBank
        ? `${questionNo}.`
        : `${questionNo}. ${settings.subTitle || "다음 글의 빈칸에 들어갈 말로 가장 적절한 것을 고르시오."}`
      ));

      if (sourceExamShortLabel) {
        metaLine.appendChild(createEl("span", {
          color: "#1e3a8a",
          fontSize: "8px",
          fontWeight: "900",
          whiteSpace: "nowrap",
        }, `[${sourceExamShortLabel}]`));
      }

      block.appendChild(metaLine);
    }

    const context = createEl("p", {
      margin: isWordBank ? "0" : "0 0 5px",
      padding: "6px 8px",
      border: "1px solid #e2e8f0",
      borderRadius: "8px",
      backgroundColor: "#f8fafc",
      fontSize: `${settings.questionFontSize}px`,
      fontWeight: "650",
      lineHeight: String(settings.questionLineHeight),
      whiteSpace: "pre-wrap",
      overflowWrap: "break-word",
      wordBreak: "keep-all",
    });

    if (isReplacement && hasReplacementWord) {
      appendReplacementQuestionParts(context, replacementParts);
    } else {
      context.appendChild(document.createTextNode(questionBody));
    }

    block.appendChild(context);

    if (isReplacement) {
      const replacementGuideLine = createEl("div", {
        margin: "0 0 5px",
        display: "flex",
        alignItems: "center",
        justifyContent: "space-between",
        gap: "8px",
        color: "#1e3a8a",
        fontSize: `${Math.max(7.8, settings.questionFontSize - 0.4)}px`,
        fontWeight: "900",
        lineHeight: "1.2",
      });

      replacementGuideLine.appendChild(createEl("span", {
        minWidth: "0",
        overflow: "hidden",
        textOverflow: "ellipsis",
        whiteSpace: "nowrap",
      }, `${questionNo}. ${getReplacementGuideText()}`));

      if (sourceExamShortLabel) {
        replacementGuideLine.appendChild(createEl("span", {
          color: "#1e3a8a",
          fontSize: "8px",
          fontWeight: "900",
          whiteSpace: "nowrap",
        }, `[${sourceExamShortLabel}]`));
      }

      block.appendChild(replacementGuideLine);
    }

    if (!isWordBank) {
      const options = createEl("div", {
        display: "grid",
        gridTemplateColumns: "1fr 1fr",
        gap: "2px 12px",
        fontSize: `${Math.max(7.8, settings.questionFontSize - 0.3)}px`,
        lineHeight: "1.15",
        fontWeight: "850",
        color: "#334155",
      });

      (item.options || []).slice(0, 4).forEach((option, optionIndex) => {
        options.appendChild(createEl("div", {}, `${toCircleNumber(optionIndex + 1)} ${option}`));
      });

      block.appendChild(options);
    }

    content.appendChild(block);
  });

  page.appendChild(content);

  return page;
}

function createAnswerPdfPage(pageItems, startIndex, settings, meta, wordBankOptions = []) {
  const isWordBank = settings?.questionOutputType === "wordBank";

  const page = createEl("div", {
    width: "794px",
    minHeight: "1123px",
    boxSizing: "border-box",
    padding: "26px 34px",
    backgroundColor: "#ffffff",
    color: "#0f172a",
    fontFamily: "Pretendard, Noto Sans KR, Malgun Gothic, Arial, sans-serif",
  });

  page.appendChild(createExportHeader(settings, meta, "answer"));

  const list = createEl("div", {
    display: "grid",
    gridTemplateColumns: "1fr",
    gap: `${settings.answerItemGap}px`,
  });

  const appendOriginalContextWithUnderline = (parent, originalContextText, answerWord) => {
    const wrapper = createEl("div", {
      marginTop: "4px",
      color: "#92400e",
      fontWeight: "800",
      wordBreak: "break-word",
      overflowWrap: "anywhere",
    });

    wrapper.appendChild(document.createTextNode("원문: "));

    const regex = getTargetWordFormRegex(answerWord, "gi");
    const sourceText = String(originalContextText || "");

    if (!regex) {
      wrapper.appendChild(document.createTextNode(sourceText));
      parent.appendChild(wrapper);
      return;
    }

    let lastIndex = 0;
    let hasMatch = false;

    sourceText.replace(regex, (matchedText, offset) => {
      hasMatch = true;

      if (offset > lastIndex) {
        wrapper.appendChild(document.createTextNode(sourceText.slice(lastIndex, offset)));
      }

      wrapper.appendChild(createEl("span", {
        color: "#92400e",
        fontWeight: "900",
        borderBottom: "1.8px solid #92400e",
        paddingBottom: "1px",
      }, matchedText));

      lastIndex = offset + matchedText.length;
      return matchedText;
    });

    if (!hasMatch) {
      wrapper.appendChild(document.createTextNode(sourceText));
      parent.appendChild(wrapper);
      return;
    }

    if (lastIndex < sourceText.length) {
      wrapper.appendChild(document.createTextNode(sourceText.slice(lastIndex)));
    }

    parent.appendChild(wrapper);
  };

  pageItems.forEach((item, localIndex) => {
    const questionNo = startIndex + localIndex + 1;
    const answerIndex = item.answerIndex ?? 0;
    const answerNo = isWordBank
      ? getWordBankAnswerNumber(item, wordBankOptions)
      : toCircleNumber(answerIndex + 1);
    const answerWord = item.answerWord || item.word;
    const answerMeaning = item.answerMeaning || item.meaning;
    const sourceExamName = String(item.sourceExamName || "").trim();
    const originalContextText = cleanPdfText(item.exampleSentence || item.targetSentence || item.contextText || "");

    const block = createEl("section", {
      padding: "9px 11px",
      border: "1px solid #cbd5e1",
      borderRadius: "10px",
      backgroundColor: "#f8fafc",
      fontSize: `${settings.answerFontSize}px`,
      lineHeight: String(settings.answerLineHeight),
      breakInside: "avoid",
      pageBreakInside: "avoid",
    });

    const answerLine = createEl("div", {
      display: "flex",
      alignItems: "flex-start",
      justifyContent: "space-between",
      gap: "10px",
      color: "#1e3a8a",
      fontWeight: "900",
      marginBottom: "5px",
    });

    if (isWordBank) {
      const answerText = [
        answerNo ? `${answerNo} ${answerWord}` : answerWord,
        settings.showMeaning && answerMeaning ? `- ${answerMeaning}` : "",
      ].filter(Boolean).join(" ");

      answerLine.appendChild(createEl("span", {}, `${questionNo}. ${answerText}`));

      const sourceParts = [];
      if (settings.showAnswerSource && sourceExamName) sourceParts.push(`[${sourceExamName}]`);
      if (settings.showAnswerPageNo && item.pageNo) sourceParts.push(`PDF p.${item.pageNo}`);

      if (sourceParts.length) {
        answerLine.appendChild(createEl("span", {
          color: "#1e3a8a",
          fontSize: `${Math.max(8, settings.answerFontSize - 1)}px`,
          fontWeight: "900",
          whiteSpace: "nowrap",
        }, sourceParts.join(" · ")));
      }
    } else {
      answerLine.appendChild(createEl("span", {}, `${questionNo}. 정답 ${answerNo} ${answerWord} / ${answerMeaning}`));

      if (sourceExamName) {
        answerLine.appendChild(createEl("span", {
          color: "#1e3a8a",
          fontSize: `${Math.max(8, settings.answerFontSize - 1)}px`,
          fontWeight: "900",
          whiteSpace: "nowrap",
        }, `[${sourceExamName}]`));
      }
    }

    block.appendChild(answerLine);

    if (!isWordBank) {
      const optionMeaningRows = (item.options || []).slice(0, 4).map((option, optionIndex) => ({
        option,
        meaning: item.optionMeanings?.[optionIndex] || "",
        isAnswer: optionIndex === answerIndex,
        label: toCircleNumber(optionIndex + 1),
      }));

      if (optionMeaningRows.length) {
        const optionBox = createEl("div", {
          marginTop: "5px",
          marginBottom: originalContextText || item.translation ? "6px" : "0",
          padding: "7px 8px",
          borderRadius: "8px",
          backgroundColor: "#ffffff",
          border: "1px solid #e2e8f0",
        });

        optionBox.appendChild(createEl("div", {
          marginBottom: "4px",
          color: "#475569",
          fontSize: `${Math.max(8, settings.answerFontSize - 1)}px`,
          fontWeight: "900",
        }, "보기 뜻"));

        optionMeaningRows.forEach((row) => {
          const optionText = `${row.label} ${row.option}${row.meaning ? ` / ${row.meaning}` : ""}`;

          optionBox.appendChild(createEl("div", {
            marginTop: "2px",
            color: row.isAnswer ? "#1e3a8a" : "#b45353",
            backgroundColor: row.isAnswer ? "#eff6ff" : "#fff1f2",
            borderRadius: "6px",
            padding: "2px 5px",
            fontWeight: row.isAnswer ? "900" : "800",
          }, optionText));
        });

        block.appendChild(optionBox);
      }
    }

    if (originalContextText) {
      appendOriginalContextWithUnderline(block, originalContextText, answerWord);
    }

    if (settings.showTranslation && item.translation) {
      block.appendChild(createEl("div", {
        marginTop: "4px",
        color: "#334155",
        fontWeight: "750",
      }, `해석: ${item.translation}`));
    }

    list.appendChild(block);
  });

  page.appendChild(list);

  return page;
}

function buildPrintDocumentHtml(pages, title) {
  const styles = `
    <style>
      * { box-sizing: border-box; }
      body {
        margin: 0;
        background: #ffffff;
        color: #0f172a;
        font-family: Pretendard, "Noto Sans KR", "Malgun Gothic", Arial, sans-serif;
      }
      .print-page {
        width: 210mm;
        min-height: 297mm;
        margin: 0 auto;
        page-break-after: always;
        background: #ffffff;
      }
      .print-page:last-child {
        page-break-after: auto;
      }
      @page {
        size: A4;
        margin: 0;
      }
      @media print {
        body {
          -webkit-print-color-adjust: exact;
          print-color-adjust: exact;
        }
      }
    </style>
  `;

  const pageHtml = pages
    .map((page) => `<div class="print-page">${page.outerHTML}</div>`)
    .join("");

  return `
    <!doctype html>
    <html>
      <head>
        <meta charset="utf-8" />
        <title>${title}</title>
        ${styles}
      </head>
      <body>
        ${pageHtml}
        <script>
          window.onload = function () {
            setTimeout(function () {
              window.focus();
              window.print();
            }, 300);
          };
        </script>
      </body>
    </html>
  `;
}

async function exportCandidatesPdf({
  candidates,
  type = "question",
  settings,
  meta,
}) {
  const printable = candidates || [];
  if (!printable.length) {
    throw new Error(type === "answer" ? "정답지로 만들 사용 후보가 없습니다." : "문제지로 만들 사용 후보가 없습니다.");
  }

  const isWordBank = settings?.questionOutputType === "wordBank";
  const wordBankOptions = isWordBank ? buildWordBankOptionsFromCandidates(printable) : [];

  const resolvedSettings = isWordBank && type === "answer" && settings.answerTitle === DEFAULT_EXPORT_SETTINGS.answerTitle
    ? { ...settings, answerTitle: "기출문맥 보기 선택형 정답지" }
    : settings;

  const perPage = type === "answer"
    ? (isWordBank ? 10 : 5)
    : 10;

  const pages = [];
  for (let i = 0; i < printable.length; i += perPage) {
    const pageItems = printable.slice(i, i + perPage);
    const page = type === "answer"
      ? createAnswerPdfPage(pageItems, i, resolvedSettings, meta, wordBankOptions)
      : createQuestionPdfPage(pageItems, i, resolvedSettings, meta, wordBankOptions);

    pages.push(page);
  }

  const printTitle = type === "answer" ? resolvedSettings.answerTitle : resolvedSettings.title;
  const printWindow = window.open("", "_blank", "width=900,height=1000");

  if (!printWindow) {
    throw new Error("인쇄 창을 열 수 없습니다. 브라우저 팝업 차단을 해제해주세요.");
  }

  printWindow.document.open();
  printWindow.document.write(buildPrintDocumentHtml(pages, printTitle));
  printWindow.document.close();
}
function downloadCandidatesAsTxt(candidates, dayWords, allWords, difficulty) {
  const usedCandidates = getPrintableCandidates(candidates, dayWords, allWords, difficulty);
  const text = usedCandidates
    .map((item, index) => {
      const optionText = item.options
        .map((option, optionIndex) => `${toCircleNumber(optionIndex + 1)} ${option}`)
        .join("   ");

      return [
        `${String(index + 1).padStart(2, "0")}. [DAY ${item.dayNo}] ${item.word} / ${item.meaning}`,
        `출처: ${item.sourceType || item.sourceLabel} / PDF p.${item.pageNo} / 인식 확실도: ${item.confidence}`,
        item.translation ? `해석: ${item.translation}` : "",
        "",
        item.blankContext,
        "",
        optionText,
        `정답: ${toCircleNumber((item.answerIndex ?? 0) + 1)} ${item.answerWord} / ${item.answerMeaning}`,
      ].filter((line) => line !== "").join("\n");
    })
    .join("\n\n━━━━━━━━━━━━━━━━━━━━\n\n");

  const blob = new Blob([text], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = "기출문맥_샘플문제.txt";
  a.click();
  URL.revokeObjectURL(url);
}

// ─────────────────────────────────────────────
// 새 방식 v2.0 : 예문 엑셀 하나로 시험지와 정답지를 만든다. (PDF를 쓰지 않는다)
// 아래 이름은 모두 Sheet로 시작하고, 이전 방식의 코드와 섞이지 않는다.
// ─────────────────────────────────────────────
const SHEET_TYPES = [
  { id: "choice", label: "4지선다형" },
  { id: "bank", label: "보기 선택형" },
  { id: "replace", label: "문맥 교체형" },
];
const SHEET_LEVELS = [
  ["easy", "쉬움"],
  ["normal", "보통"],
  ["hard", "어려움"],
  ["extreme", "최고난도"],
];
const SHEET_SORTS = [
  ["day", "DAY 순"],
  ["star", "중요도 순"],
  ["count", "기출 많은 순"],
  ["recent", "최근 기출 순"],
  ["abc", "알파벳 순"],
];
const SHEET_PAGE_MAX = 10;
const SHEET_BANK_EXTRA = 5;
const SHEET_TYPE_MAX = 200;
const SHEET_PLAN_MAX = 20;
const SHEET_ANSWER_PAGE_MAX = 30;
const SHEET_WIDTH = 794;
const SHEET_HEIGHT = 1123;
const SHEET_FONT = 'Pretendard, "Noto Sans KR", "Malgun Gothic", Arial, sans-serif';
const SHEET_EMPTY_COUNTS = { choice: 0, bank: 0, replace: 0 };
const SHEET_DEFAULT_COND = { days: [], from: 1, to: 50, stars: [], examOnly: false, yearFrom: 0, yearTo: 0, schools: [], minCount: 1, level: "normal" };
const SHEET_DEFAULT_SETTINGS = {
  title: "예문 빈칸 테스트",
  answerTitle: "예문 빈칸 테스트 정답지",
  answerPages: 0,
  wrongMode: "word",
  showName: true,
  showScore: true,
  showStar: false,
  showExam: false,
  showDate: false,
  showDay: true,
  showPage: false,
  showCount: false,
  answerStar: true,
  answerExam: true,
  answerTranslation: true,
  fit: false,
  testSize: 13.5,
  testFitSize: null,
  testLine: 1.4,
  answerSize: 12.5,
  answerFitSize: null,
  answerLine: 1.5,
  optionRows: "two",
};
const SHEET_COLUMNS = {
  no: ["번호", "No", "no."],
  day: ["DAY"],
  en: ["단어", "영단어", "영어", "word"],
  ko: ["뜻", "의미", "한국어", "meaning"],
  ex: ["예문", "example"],
  tr: ["해석", "예문 해석", "translation"],
  star: ["중요도", "별"],
  src: ["출제 학교", "출제 정보", "출제 학교/시험명", "기출"],
};
const SHEET_COLUMN_LABELS = { no: "번호", day: "DAY", en: "단어", ko: "뜻", ex: "예문", tr: "해석" };

// ── 엑셀 읽기 ──
function findSheetColumns(rows) {
  for (let index = 0; index < Math.min(rows.length, 30); index += 1) {
    const cells = (Array.isArray(rows[index]) ? rows[index] : []).map(normalizeExcelHeader);
    const columns = {};
    Object.entries(SHEET_COLUMNS).forEach(([key, names]) => {
      const found = names.map((name) => cells.indexOf(normalizeExcelHeader(name))).find((position) => position >= 0);
      if (found !== undefined) columns[key] = found;
    });
    if (columns.en !== undefined && columns.ko !== undefined) return { index, columns };
  }
  return null;
}

// 엑셀에 "of land"가 "ofland"처럼 붙어 있는 것을 띄어 준다. (ofl로 시작하는 영어 단어는 없다)
function splitSheetLines(value, isEnglish) {
  return String(value || "")
    .split(/\r?\n/)
    .map((line) => line.replace(/\s+/g, " ").trim())
    .map((line) => (isEnglish ? line.replace(/\b([Oo]f)(?=l[a-z])/g, "$1 ") : line))
    .filter(Boolean);
}

function parseSheetSources(value) {
  return String(value || "")
    .split(/[\r\n,/;]+/)
    .map((text) => text.trim())
    .filter(Boolean)
    .map((text) => {
      const match = text.match(/^(.*?)\s*((?:19|20)\d{2})/);
      return match ? [match[1].trim(), Number(match[2])] : [text, 0];
    })
    .filter(([school]) => school)
    .sort((a, b) => b[1] - a[1]);
}

function parseSheetRows(rows) {
  const header = findSheetColumns(rows);
  if (!header) throw new Error("제목 줄을 찾을 수 없습니다. 번호, DAY, 단어, 뜻, 예문, 해석 칸이 있는지 확인해 주세요.");

  const { index, columns } = header;
  const missing = Object.keys(SHEET_COLUMN_LABELS).filter((key) => columns[key] === undefined);
  if (missing.length) throw new Error(`엑셀에 ${missing.map((key) => SHEET_COLUMN_LABELS[key]).join(", ")} 칸이 없습니다.`);

  const words = [];
  const dayCounts = new Map();
  let day = 1;
  rows.slice(index + 1).forEach((row) => {
    const read = (key) => (columns[key] === undefined ? "" : row?.[columns[key]] ?? "");
    const en = String(read("en")).replace(/\s+/g, " ").trim();
    const ko = String(read("ko")).replace(/\s+/g, " ").trim();
    if (!en || !ko) return;
    day = Number(String(read("day")).match(/\d+/)?.[0]) || day;
    const pos = (dayCounts.get(day) || 0) + 1;
    dayCounts.set(day, pos);
    const starText = String(read("star"));
    const star = (starText.match(/★/g) || []).length || Number(starText.match(/[1-3]/)?.[0]) || 0;
    words.push({
      i: words.length,
      no: Number(String(read("no")).match(/\d+/)?.[0]) || words.length + 1,
      day,
      pos,
      star: Math.min(3, star),
      en,
      ko,
      ex: splitSheetLines(read("ex"), true),
      tr: splitSheetLines(read("tr"), false),
      src: parseSheetSources(read("src")),
    });
  });
  if (!words.length) throw new Error("엑셀에서 단어를 찾지 못했습니다.");
  return { words, hasStar: columns.star !== undefined, hasExam: columns.src !== undefined };
}

async function readSheetFile(file) {
  const workbook = XLSX.read(await file.arrayBuffer(), { type: "array" });
  const sheets = workbook.SheetNames.map((name) => XLSX.utils.sheet_to_json(workbook.Sheets[name], { header: 1, defval: "" }));
  return { ...parseSheetRows(sheets.find((rows) => findSheetColumns(rows)) || sheets[0] || []), fileName: file.name };
}

function getSheetBookInfo(words) {
  const days = [...new Set(words.map((word) => word.day))].sort((a, b) => a - b);
  const schools = new Map();
  let yearFrom = 9999;
  let yearTo = 0;
  words.forEach((word) => word.src.forEach(([school, year]) => {
    schools.set(school, (schools.get(school) || 0) + 1);
    if (year) {
      yearFrom = Math.min(yearFrom, year);
      yearTo = Math.max(yearTo, year);
    }
  }));
  return {
    days,
    maxPos: words.reduce((max, word) => Math.max(max, word.pos), 1),
    schools: [...schools].sort((a, b) => a[0].localeCompare(b[0], "ko")),
    yearFrom: yearTo ? yearFrom : 0,
    yearTo,
  };
}

// ── 빈칸 만들기 ──
// 불규칙하게 바뀌는 단어. 앞이 원형의 끝부분이고 뒤가 바뀐 모양이다. (withdraw는 draw로 찾는다)
const SHEET_IRREGULAR_FORMS = Object.fromEntries(
  ("arise:arose,arisen awake:awoke,awoken bear:bore,borne,born beat:beaten become:became begin:began,begun bend:bent beseech:besought bid:bade,bidden bind:bound bite:bit,bitten bleed:bled blow:blew,blown break:broke,broken breed:bred bring:brought build:built burn:burnt buy:bought catch:caught choose:chose,chosen cling:clung come:came creep:crept deal:dealt dig:dug do:did,done,does draw:drew,drawn drink:drank,drunk drive:drove,driven dwell:dwelt eat:ate,eaten fall:fell,fallen feed:fed feel:felt fight:fought find:found flee:fled fling:flung fly:flew,flown forbid:forbade,forbidden forget:forgot,forgotten freeze:froze,frozen get:got,gotten give:gave,given go:went,gone,goes grind:ground grow:grew,grown hang:hung have:had,has hear:heard hide:hid,hidden hold:held keep:kept kneel:knelt know:knew,known lade:laden lay:laid lead:led lean:leant leap:leapt leave:left lend:lent lie:lay,lain light:lit lose:lost make:made mean:meant meet:met mow:mown pay:paid rend:rent ride:rode,ridden ring:rang,rung rise:rose,risen run:ran sake:sook,saken say:said see:saw,seen seek:sought sell:sold send:sent sew:sewn shake:shook,shaken shear:shorn shine:shone shoot:shot show:shown shrink:shrank,shrunk,shrunken sing:sang,sung sink:sank,sunk,sunken sit:sat slay:slew,slain sleep:slept slide:slid sling:slung smite:smote,smitten sow:sown speak:spoke,spoken speed:sped spend:spent spin:spun spit:spat spring:sprang,sprung stand:stood steal:stole,stolen stick:stuck sting:stung stink:stank,stunk stride:strode,stridden strike:struck,stricken strive:strove,striven swear:swore,sworn sweep:swept swell:swollen swim:swam,swum swing:swung take:took,taken teach:taught tear:tore,torn tell:told think:thought throw:threw,thrown tread:trod,trodden wake:woke,woken wear:wore,worn weave:wove,woven weep:wept win:won wind:wound wring:wrung write:wrote,written " +
    "f:ves fe:ves man:men foot:feet tooth:teeth goose:geese mouse:mice child:children person:people us:i um:a on:a a:ae is:es ex:ices ix:ices ie:ying y:ier,iest,ily le:ly e:er,est")
    .split(" ")
    .map((text) => {
      const [base, forms] = text.split(":");
      return [base, forms.split(",")];
    })
);

// 글자 수를 바꾸지 않고 악센트·대문자·특수 기호만 맞춘다.
function foldSheetText(text) {
  return String(text || "")
    .split("")
    .map((letter) => letter.normalize("NFD")[0].toLowerCase())
    .join("")
    .replace(/[‐‑‒–—]/g, "-")
    .replace(/[‘’]/g, "'");
}

function getSheetWordForms(base) {
  const forms = new Set([base, ...(/[^a-z]/.test(base) ? [] : getWordForms(base)), `${base}s`, `${base}er`, `${base}est`, `${base}ly`]);
  for (let size = 1; size <= base.length; size += 1) {
    const changed = SHEET_IRREGULAR_FORMS[base.slice(-size)];
    if (changed && !/[^a-z]/.test(base.slice(-size))) changed.forEach((form) => forms.add(base.slice(0, -size) + form));
  }
  if (/[aeiou][bdglmnprstz]$/.test(base)) ["ed", "ing", "er", "est"].forEach((ending) => forms.add(base + base.at(-1) + ending));
  return [...forms];
}

function findSheetBlank(en, sentence) {
  const base = foldSheetText(en).trim();
  const text = foldSheetText(sentence);
  const search = (forms) => {
    const body = forms
      .sort((a, b) => b.length - a.length)
      .map((form) => form.split(/[-\s]+/).map(escapeRegex).join("[-\\s]+"))
      .join("|");
    return [...text.matchAll(new RegExp(`(^|[^a-z])(${body})(?![a-z])`, "g"))].map((match) => [match.index + match[1].length, match[2].length]);
  };
  let hits = search([base]);
  const isBase = hits.length > 0;
  if (!isBase) hits = search(getSheetWordForms(base));
  if (!hits.length) return null;

  const parts = [];
  let last = 0;
  hits.forEach(([start, size]) => {
    if (start > last) parts.push({ text: sentence.slice(last, start) });
    parts.push({ text: sentence.slice(start, start + size), hit: true, first: start === 0 });
    last = start + size;
  });
  if (last < sentence.length) parts.push({ text: sentence.slice(last) });
  return { parts, isBase };
}

const sheetBlankCache = new WeakMap();

function getSheetBlanks(word) {
  if (!sheetBlankCache.has(word)) sheetBlankCache.set(word, word.ex.map((sentence) => findSheetBlank(word.en, sentence)));
  return sheetBlankCache.get(word);
}

const canMakeSheetBlank = (word) => getSheetBlanks(word).some(Boolean);
const hasSheetBaseBlank = (word) => getSheetBlanks(word).some((blank) => blank?.isBase);

// ── 오답 고르기 ──
const SHEET_WORD_ENDINGS = ["iveness", "fulness", "ology", "itude", "atory", "uate", "matic", "ify", "ability", "ibility", "entiate", "ically", "ations", "iture", "ation", "ition", "ative", "ments", "ement", "worthy", "ment", "ness", "hood", "ship", "less", "some", "like", "ward", "down", "ance", "ence", "ancy", "ency", "able", "ible", "tion", "sion", "ious", "eous", "uous", "ical", "ally", "ized", "ised", "izing", "iate", "ize", "ise", "ing", "ion", "ity", "ive", "ous", "ful", "ism", "ist", "ant", "ent", "ary", "ory", "ry", "ial", "ual", "ate", "ed", "er", "or", "ly", "al", "ic", "es", "en", "th", "s", "y", "e", "i", "o", ""];
const sheetStemCache = new Map();

function getSheetStems(key) {
  if (!sheetStemCache.has(key)) {
    const strip = (value) => SHEET_WORD_ENDINGS.filter((ending) => value.endsWith(ending) && value.length - ending.length >= 3).map((ending) => (ending ? value.slice(0, -ending.length) : value));
    sheetStemCache.set(key, new Set(strip(key).flatMap(strip).flatMap((stem) => [stem, stem.replace(/(.)\1$/, "$1")])));
  }
  return sheetStemCache.get(key);
}

// accomplish - accomplishment처럼 모양만 바뀐 단어인지 본다.
function isSameSheetFamily(first, second) {
  if (!first || !second || first[0] !== second[0]) return first === second;
  if (Math.min(first.length, second.length) >= 5 && (first.startsWith(second) || second.startsWith(first))) return true;
  const stems = getSheetStems(second);
  for (const stem of getSheetStems(first)) if (stems.has(stem)) return true;
  return false;
}

function getSheetPos(meaning) {
  const found = String(meaning || "").match(/(?:^|[^a-z])(n|vt|vi|v|ad|adv|adj|a)\./gi) || [];
  return new Set(found.map((text) => text.replace(/[^a-z]/gi, "").toLowerCase()).map((text) => (text.startsWith("v") ? "v" : text.startsWith("ad") && text !== "adj" ? "ad" : text[0])));
}

// 괄호 안 설명과 품사 표시를 뺀 뜻을 하나씩 나눈다.
function getSheetMeanings(meaning) {
  return String(meaning || "")
    .replace(/\([^()]*\)|\[[^\]]*\]|<[^>]*>|〈[^〉]*〉/g, "")
    .replace(/(^|[^a-z])(?:(?:n|v|vt|vi|a|ad|adj|adv|prep|conj|pron|int|interj|aux|art|phr|pl)\s*\.\s*)+/gi, "$1")
    .split(/[,;/\n①-⑳]/)
    .map((part) => part.trim())
    .filter((part) => /[가-힣a-z]/i.test(part));
}

const hasSharedSheetMeaning = (first, second) => first.some((a) => second.some((b) => a === b || (Math.min(a.length, b.length) >= 2 && (a.includes(b) || b.includes(a)))));

const sheetBookCache = new WeakMap();

function getSheetBook(words) {
  if (!sheetBookCache.has(words)) {
    const items = words.map((word) => ({ word, key: normalizeEnglishWord(foldSheetText(word.en)), pos: getSheetPos(word.ko), meanings: getSheetMeanings(word.ko).map((part) => part.replace(/[^가-힣a-z]/gi, "")).filter(Boolean) }));
    sheetBookCache.set(words, { items, hard: new Map(), extreme: new Map() });
  }
  return sheetBookCache.get(words);
}

// a를 b로 바꾸려면 글자를 몇 번 고쳐야 하는지 센다. 이웃한 두 글자가 뒤바뀐 것은 한 번으로 센다.
function getSheetLetterDistance(a, b) {
  let before = [];
  let prev = Array.from({ length: b.length + 1 }, (_, idx) => idx);
  for (let i = 1; i <= a.length; i += 1) {
    const row = [i];
    for (let j = 1; j <= b.length; j += 1) {
      row[j] = Math.min(prev[j] + 1, row[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) row[j] = Math.min(row[j], before[j - 2] + 1);
    }
    before = prev;
    prev = row;
  }
  return prev[b.length];
}

function countSameSheetLetters(a, b, fromEnd) {
  let count = 0;
  while (count < 4 && count < a.length && count < b.length && (fromEnd ? a[a.length - 1 - count] === b[b.length - 1 - count] : a[count] === b[count])) count += 1;
  return count;
}

// 어려움: 이전 방식의 철자 점수를 그대로 쓴다.
function getHardSheetItems(book, target) {
  if (!book.hard.has(target.word.i)) {
    book.hard.set(target.word.i, book.items
      .map((item) => ({ item, score: getSpellingSimilarityScore(target.key, item.key, "hard") }))
      .filter(({ score }) => score > 0)
      .sort((a, b) => b.score - a.score)
      .slice(0, 300)
      .map(({ item }) => item));
  }
  return book.hard.get(target.word.i);
}

// 최고난도: 품사가 같은 단어를 전체 철자 45, 앞 철자 45, 끝 철자 10점으로 매긴다. (단어 테스트지 v6.5와 같은 기준)
function getExtremeSheetItems(book, target) {
  if (!book.extreme.has(target.word.i)) {
    const found = [];
    book.items.forEach((item) => {
      if (item.key === target.key || (target.pos.size && ![...item.pos].some((value) => target.pos.has(value)))) return;
      const start = countSameSheetLetters(target.key, item.key, false);
      const end = countSameSheetLetters(target.key, item.key, true);
      if (!start && end < 2) return;
      const likeness = 1 - getSheetLetterDistance(target.key, item.key) / Math.max(target.key.length, item.key.length);
      found.push({ item, score: 45 * likeness + 45 * (start / 4) + 10 * (end / 4) });
    });
    book.extreme.set(target.word.i, found.sort((a, b) => b.score - a.score).slice(0, 300).map(({ item }) => item));
  }
  return book.extreme.get(target.word.i);
}

// 정답(answers)과 뜻이 겹치거나 모양만 바뀐 단어를 빼고 오답 번호를 고른다.
function pickSheetWrong({ words, cond, target, answers = [target], count, avoid = [], accept, samePos = false }) {
  const book = getSheetBook(words);
  const main = book.items[target];
  const answerItems = answers.map((index) => book.items[index]);
  const blocked = new Set([...avoid, ...answers]);
  const picked = [];
  const take = (list, posOnly) => {
    for (const item of list) {
      if (picked.length >= count) return;
      if (blocked.has(item.word.i) || !item.key || (accept && !accept(item.word.en))) continue;
      if (posOnly && main.pos.size && ![...item.pos].some((value) => main.pos.has(value))) continue;
      if (answerItems.some((answer) => isSameSheetFamily(answer.key, item.key) || hasSharedSheetMeaning(answer.meanings, item.meanings))) continue;
      if (picked.some((other) => isSameSheetFamily(other.key, item.key))) continue;
      picked.push(item);
      blocked.add(item.word.i);
    }
  };
  const lists = [];
  if (cond.level === "easy") {
    const days = new Set(cond.days);
    lists.push(shuffleSheet(book.items.filter((item) => days.has(item.word.day))));
  }
  if (cond.level === "extreme") lists.push(getExtremeSheetItems(book, main));
  lists.forEach((list) => {
    if (samePos) take(list, true);
    take(list, false);
  });
  if (picked.length < count) {
    const next = cond.level === "hard" || cond.level === "extreme" ? getHardSheetItems(book, main) : shuffleSheet(book.items);
    if (samePos) take(next, true);
    take(next, false);
  }
  if (picked.length < count) take(shuffleSheet(book.items), false);
  return picked.map((item) => item.word.i);
}

const startsWithSheetVowel = (text) => (/^[aeiouàâéèêô]/i.test(text) && !/^(?:uni(?![nmd])|unanim|use|usu|usa|usur|eu|ewe|one\b|once|ubiq|uto|ura|uri)/i.test(text)) || /^(?:hour|honest|hono|heir)/i.test(text);

// 빈칸 앞이 a, an이면 같은 관사가 붙는 단어만 보기로 쓴다.
function getSheetArticleRule(blank) {
  const index = blank.parts.findIndex((part) => part.hit);
  const article = (blank.parts[index - 1]?.text || "").match(/(?:^|[\s"“‘'(])(an?)\s+$/i)?.[1]?.toLowerCase();
  return article ? (en) => startsWithSheetVowel(en) === (article === "an") : undefined;
}

// ── 단어 고르기와 문제 만들기 ──
function getSheetExamCount(word, cond) {
  return word.src.filter(([school, year]) => (!cond.yearFrom || year >= cond.yearFrom) && (!cond.yearTo || year <= cond.yearTo) && (!cond.schools.length || cond.schools.includes(school))).length;
}

function getSheetRangeWords(words, cond) {
  const days = new Set(cond.days);
  return words.filter((word) => days.has(word.day) && word.pos >= cond.from && word.pos <= cond.to);
}

function getSheetPool(words, cond) {
  return getSheetRangeWords(words, cond).filter((word) => (!cond.stars.length || cond.stars.includes(word.star)) && (!cond.examOnly || getSheetExamCount(word, cond) >= cond.minCount));
}

// 고른 DAY에서 번갈아 한 개씩 나오도록 줄을 세운다.
function lineUpSheetWords(pool) {
  const groups = new Map();
  shuffleSheet(pool).forEach((word) => {
    if (!groups.has(word.day)) groups.set(word.day, []);
    groups.get(word.day).push(word);
  });
  const lists = shuffleSheet([...groups.values()]);
  const line = [];
  for (let round = 0; line.length < pool.length; round += 1) lists.forEach((list) => list[round] && line.push(list[round]));
  return line;
}

function shuffleSheet(items) {
  const list = [...items];
  for (let index = list.length - 1; index > 0; index -= 1) {
    const other = Math.floor(Math.random() * (index + 1));
    [list[index], list[other]] = [list[other], list[index]];
  }
  return list;
}

const getSheetTotal = (counts) => SHEET_TYPES.reduce((sum, { id }) => sum + (Number(counts[id]) || 0), 0);

// 한 쪽에 10문제씩 나눈다. 직접 나눌 때는 적은 그대로 쓴다.
function getSheetPagePlan(split, counts, plan) {
  if (split === "manual") return plan.filter((page) => getSheetTotal(page) > 0).map((page) => SHEET_TYPES.flatMap(({ id }) => Array(Number(page[id]) || 0).fill(id)));
  const slots = SHEET_TYPES.flatMap(({ id }) => Array(Number(counts[id]) || 0).fill(id));
  return Array.from({ length: Math.ceil(slots.length / SHEET_PAGE_MAX) }, (_, index) => slots.slice(index * SHEET_PAGE_MAX, (index + 1) * SHEET_PAGE_MAX));
}

function makeSheetQuestion({ words, cond, type, word, example, tried }) {
  const blanks = getSheetBlanks(word);
  const first = type === "replace" ? blanks.findIndex((blank) => blank?.isBase) : -1;
  const ex = example ?? (first >= 0 ? first : blanks.findIndex(Boolean));
  const question = { type, w: word.i, ex, options: [], answer: 0 };
  if (tried) question.tried = tried;
  if (type === "bank") return question;

  const accept = getSheetArticleRule(blanks[ex]);
  const wrong = pickSheetWrong({ words, cond, target: word.i, count: 3, accept });
  question.options = shuffleSheet([word.i, ...wrong]);
  question.answer = question.options.indexOf(word.i);
  if (type === "replace") [question.wrong] = pickSheetWrong({ words, cond, target: word.i, count: 1, avoid: wrong, accept, samePos: true });
  return question;
}

// 보기 칸 = 그 쪽의 정답 + 다른 단어 5개. keep이 있으면 쓸 수 있는 것은 자리를 바꾸지 않는다.
function makeSheetBank({ words, cond, page, used, keep }) {
  const answers = page.filter((item) => item.type === "bank").map((item) => item.w);
  if (!answers.length) return [];
  const book = getSheetBook(words);
  const isSafe = (index) => !used.has(index) && !answers.some((answer) => isSameSheetFamily(book.items[answer].key, book.items[index].key) || hasSharedSheetMeaning(book.items[answer].meanings, book.items[index].meanings));
  const extras = (keep || []).filter((index) => !answers.includes(index) && isSafe(index)).slice(0, SHEET_BANK_EXTRA);
  const targets = shuffleSheet(answers);
  for (let turn = 0; extras.length < SHEET_BANK_EXTRA && turn < SHEET_BANK_EXTRA * 2; turn += 1) {
    extras.push(...pickSheetWrong({ words, cond, target: targets[turn % targets.length], answers, count: 1, avoid: [...used, ...extras] }));
  }
  const all = [...answers, ...extras];
  if (!keep) return shuffleSheet(all);
  const added = all.filter((index) => !keep.includes(index));
  const bank = keep.map((index) => (all.includes(index) ? index : added.shift())).filter((index) => index !== undefined);
  return [...bank, ...added];
}

function getSheetUsed(pages) {
  return new Set(pages.flatMap((page) => page.items.map((item) => item.w)));
}

const hasSheetConflict = (book, index, others) => others.some((other) => isSameSheetFamily(book.items[other].key, book.items[index].key) || hasSharedSheetMeaning(book.items[other].meanings, book.items[index].meanings));

function makeSheetExam({ words, cond, pagePlan, chosen }) {
  const book = getSheetBook(words);
  const line = lineUpSheetWords((chosen || getSheetPool(words, cond)).filter(canMakeSheetBlank));
  const asked = pagePlan.reduce((sum, page) => sum + page.length, 0);
  // 문맥 교체형은 원형 그대로 쓰인 예문이 있는 단어가 필요해서, 직접 고른 단어에서는 그런 단어를 먼저 남겨 둔다.
  let baseNeed = chosen ? pagePlan.flat().filter((type) => type === "replace").length : 0;
  const pages = pagePlan.map((slots) => {
    const items = [];
    slots.forEach((type) => {
      if (!line.length) return;
      let index = 0;
      if (type === "replace") {
        index = line.findIndex(hasSheetBaseBlank);
        baseNeed -= 1;
      } else {
        const bankWords = type === "bank" ? items.filter((item) => item.type === "bank").map((item) => item.w) : [];
        const isShort = baseNeed > 0 && line.filter(hasSheetBaseBlank).length <= baseNeed;
        const isFree = (word) => !(isShort && hasSheetBaseBlank(word));
        index = line.findIndex((word) => isFree(word) && !hasSheetConflict(book, word.i, bankWords));
        if (index < 0) index = line.findIndex(isFree);
      }
      const [word] = line.splice(Math.max(0, index), 1);
      items.push(makeSheetQuestion({ words, cond, type, word }));
    });
    return { items, bank: [] };
  }).filter((page) => page.items.length);
  const used = getSheetUsed(pages);
  pages.forEach((page) => {
    page.bank = makeSheetBank({ words, cond, page: page.items, used });
  });
  return { pages, cond, asked, made: used.size, id: Date.now() };
}

// 한 문제만 다른 단어(또는 다른 예문)로 바꾼다. 번호와 다른 문제는 그대로 둔다.
function changeSheetQuestion({ words, exam, pageIndex, itemIndex, kind }) {
  const page = exam.pages[pageIndex];
  const item = page.items[itemIndex];
  const word = words[item.w];
  let next;
  if (kind === "example") {
    const usable = getSheetBlanks(word).map((blank, index) => (blank ? index : -1)).filter((index) => index >= 0);
    next = makeSheetQuestion({ words, cond: exam.cond, type: item.type, word, example: usable[(usable.indexOf(item.ex) + 1) % usable.length], tried: item.tried });
    if (item.type !== "bank") {
      // 관사 때문에 맞지 않는 보기가 생길 때만 보기를 새로 고른다.
      const accept = getSheetArticleRule(getSheetBlanks(word)[next.ex]);
      if (!accept || [...item.options, ...(item.wrong === undefined ? [] : [item.wrong])].every((index) => index === item.w || accept(words[index].en))) next = { ...item, ex: next.ex };
    }
  } else {
    const used = getSheetUsed(exam.pages);
    const inBank = new Set(exam.pages.flatMap((other) => other.bank));
    const usable = getSheetPool(words, exam.cond).filter((other) => !used.has(other.i) && canMakeSheetBlank(other));
    if (!usable.length) return null;
    // 보기 칸에 이미 나온 단어는 다른 단어가 있으면 쓰지 않는다.
    const outside = usable.filter((other) => !inBank.has(other.i));
    const pool = outside.length ? outside : usable;
    const tried = [...(item.tried || []), item.w];
    const fresh = pool.filter((other) => !tried.includes(other.i));
    // DAY가 한쪽으로 쏠리지 않게 같은 DAY의 단어를 먼저 쓴다.
    const list = shuffleSheet(fresh.length ? fresh : pool).sort((a, b) => (b.day === word.day) - (a.day === word.day));
    const book = getSheetBook(words);
    const others = item.type === "bank" ? page.items.filter((other) => other.type === "bank" && other !== item).map((other) => other.w) : [];
    const picked = list.find((other) => (item.type !== "replace" || hasSheetBaseBlank(other)) && !hasSheetConflict(book, other.i, others)) || list[0];
    next = makeSheetQuestion({ words, cond: exam.cond, type: item.type, word: picked, tried: fresh.length ? tried : [item.w] });
  }
  const items = page.items.map((other, index) => (index === itemIndex ? next : other));
  const pages = exam.pages.map((other, index) => (index === pageIndex ? { ...other, items } : other));
  if (item.type === "bank" && kind !== "example") {
    const used = getSheetUsed(pages);
    const keep = page.bank.map((index) => (index === item.w ? next.w : index)).filter((index, position, list) => list.indexOf(index) === position);
    pages[pageIndex] = { items, bank: makeSheetBank({ words, cond: exam.cond, page: items, used, keep }) };
  }
  return { ...exam, pages };
}

// ── 표시 글자 ──
function formatSheetDays(days) {
  const groups = [];
  [...days].sort((a, b) => a - b).forEach((day) => {
    const last = groups[groups.length - 1];
    if (last && day === last[1] + 1) last[1] = day;
    else groups.push([day, day]);
  });
  const texts = groups.map(([start, end]) => (start === end ? `${start}` : end === start + 1 ? `${start}, ${end}` : `${start}~${end}`));
  return texts.length > 8 ? `DAY ${texts.slice(0, 7).join(", ")} 외` : `DAY ${texts.join(", ")}`;
}

function formatSheetSources(src, max = 3) {
  const text = src.slice(0, max).map(([school, year]) => (year ? `${school} ${year}` : school)).join(", ");
  return src.length > max ? `${text} 외 ${src.length - max}` : text;
}

function getShortSheetMeaning(ko) {
  return getSheetMeanings(ko).slice(0, 3).join(", ");
}

function getSheetSummary(cond, info) {
  const texts = [];
  if (cond.stars.length) texts.push([...cond.stars].sort((a, b) => b - a).map((star) => "★".repeat(star)).join(" "));
  if (cond.examOnly) {
    const from = cond.yearFrom || info.yearFrom;
    const to = cond.yearTo || info.yearTo;
    texts.push(from > info.yearFrom && to >= info.yearTo ? `${from}년 이후` : from > info.yearFrom || to < info.yearTo ? `${from}~${to}년` : "기출 단어");
    if (cond.schools.length) texts.push(cond.schools.length === 1 ? cond.schools[0] : `대학 ${cond.schools.length}곳`);
    if (cond.minCount > 1) texts.push(`${cond.minCount}번 이상`);
  }
  return texts.join(" · ");
}

// 정답지를 나눈다. 0은 시험지와 같게 나누는 것이다.
function splitSheetAnswers(rows, pages, setting) {
  if (!rows.length) return [];
  if (!setting) return pages.map((page) => rows.filter((row) => row.page === page.no));
  const count = Math.min(rows.length, Math.max(setting, Math.ceil(rows.length / SHEET_ANSWER_PAGE_MAX)));
  const size = Math.floor(rows.length / count);
  const rest = rows.length % count;
  let start = 0;
  return Array.from({ length: count }, (_, index) => {
    const end = start + size + (index < rest ? 1 : 0);
    const list = rows.slice(start, end);
    start = end;
    return list;
  });
}

// ── 시험지·정답지 한 쪽 ──
// 글자 크기는 쪽마다 --f(기준 크기)와 --p(여분 간격)로만 정해서, A4에 맞출 때 이 두 값만 바꾼다.
const sheetFont = (ratio) => `calc(var(--f) * ${ratio})`;
const SHEET_CARD = { border: "1px solid #cbd5e1", borderRadius: "10px", display: "flex", flexDirection: "column", justifyContent: "space-evenly", boxSizing: "border-box", position: "relative", minWidth: 0 };

const SHEET_TITLE_SIZE = 23;
const SHEET_NOTE_SIZE = 15;

// 시험지 제목과 그 오른쪽의 DAY, 쪽수. 이름, 점수 칸은 그대로 두고 자리가 모자라면 제목, DAY 순서로 글자만 줄인다.
function SheetTitle({ title, note }) {
  const titleRef = useRef(null);
  const noteRef = useRef(null);
  useLayoutEffect(() => {
    const node = titleRef.current;
    const noteNode = noteRef.current;
    const isOver = () => node.scrollWidth > node.clientWidth;
    const shrink = (target, from, min) => {
      let now = from;
      target.style.fontSize = `${now}px`;
      while (isOver() && now > min) {
        now -= 1;
        target.style.fontSize = `${now}px`;
      }
      return now;
    };
    Object.assign(node.style, { flexShrink: 1, maxWidth: "none", whiteSpace: "nowrap", lineHeight: "27.6px" });
    if (noteNode) Object.assign(noteNode.style, { fontSize: `${SHEET_NOTE_SIZE}px`, flexShrink: 0, whiteSpace: "nowrap" });
    const now = shrink(node, SHEET_TITLE_SIZE, 17);
    if (!isOver()) return;
    // 제목이 아주 길면 글자를 더 줄이지 않고 제목을 두 줄로 놓는다.
    if (!noteNode || node.scrollWidth > node.parentElement.clientWidth * 0.65) {
      Object.assign(node.style, { fontSize: "15px", lineHeight: 1.25, whiteSpace: "normal" });
      if (noteNode) Object.assign(noteNode.style, { fontSize: "13px", flexShrink: noteNode.offsetWidth > node.parentElement.clientWidth * 0.5 ? 1 : 0, whiteSpace: "normal" });
      return;
    }
    shrink(noteNode, SHEET_NOTE_SIZE, 10);
    // DAY를 아주 많이 골라 자리를 많이 차지하면 DAY만 여러 줄로 놓는다.
    if (isOver() && noteNode.offsetWidth > node.parentElement.clientWidth * 0.4) {
      Object.assign(node.style, { flexShrink: 0, maxWidth: "65%" });
      Object.assign(noteNode.style, { flexShrink: 1, whiteSpace: "normal" });
    }
    shrink(node, now, 9);
  });

  return (
    <div style={{ display: "flex", alignItems: "center", gap: "11px", minWidth: 0 }}>
      <div ref={titleRef} style={{ fontSize: `${SHEET_TITLE_SIZE}px`, fontWeight: 900, lineHeight: "27.6px", whiteSpace: "nowrap", overflow: "hidden", minWidth: 0 }}>{title}</div>
      {note && <div ref={noteRef} data-sheet-note="" style={{ fontSize: `${SHEET_NOTE_SIZE}px`, fontWeight: 800, lineHeight: 1.15, color: "#bfdbfe" }}>{note}</div>}
    </div>
  );
}

function SheetFrame({ kind, title, note, metaText, boxes, fit, top, columns, children }) {
  const list = React.Children.toArray(children);
  const half = Math.ceil(list.length / columns);
  const isSpread = fit?.fill;
  return (
    <div data-sheet-page={kind} style={{ "--f": `${fit?.size || 12}px`, "--p": `${fit?.pad || 0}px`, width: SHEET_WIDTH, height: SHEET_HEIGHT, boxSizing: "border-box", padding: "20px 26px", background: "#ffffff", color: "#0f172a", fontFamily: SHEET_FONT, letterSpacing: "normal", lineHeight: 1.3, textAlign: "left", display: "flex", flexDirection: "column", wordBreak: "keep-all", overflowWrap: "anywhere", contain: "layout size" }}>
      <div style={{ background: "#1e3a8a", color: "#ffffff", borderRadius: "10px", padding: "10px 14px", marginBottom: "9px", display: "flex", alignItems: "center", gap: "8px", flex: "none" }}>
        <div style={{ flex: 1, minWidth: 0 }}>
          {kind === "test" ? <SheetTitle title={title} note={note} /> : <div style={{ fontSize: "23px", fontWeight: 900, lineHeight: 1.2 }}>{title}</div>}
          {metaText && <div style={{ fontSize: "11px", fontWeight: 700, color: "#dbeafe", marginTop: "2px" }}>{metaText}</div>}
        </div>
        {boxes}
      </div>
      <div data-sheet-body="" style={{ flex: 1, minHeight: 0 }}>
        <div data-sheet-content="" style={{ height: "100%", display: "flex", flexDirection: "column" }}>
          {top}
          <div style={{ flex: "1 0 auto", display: "flex", gap: "8px" }}>
            {Array.from({ length: columns }, (_, column) => (
              <div key={column} style={{ flex: 1, minWidth: 0, display: "flex", flexDirection: "column", gap: "5px", justifyContent: isSpread && !fit.grow ? "space-between" : "flex-start" }}>
                {list.slice(column * half, (column + 1) * half).map((child) => React.cloneElement(child, { grow: isSpread && fit.grow }))}
              </div>
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}

function SheetNameBox({ label, width }) {
  return <div style={{ width, height: "38px", boxSizing: "border-box", padding: "0 11px", background: "#ffffff", color: "#1e3a8a", borderRadius: "8px", fontSize: "14px", fontWeight: 900, display: "flex", alignItems: "center", flex: "none" }}>{label}</div>;
}

function SheetSentence({ parts, render }) {
  return parts.map((part, index) => (part.hit ? <React.Fragment key={index}>{render(part)}</React.Fragment> : <React.Fragment key={index}>{part.text}</React.Fragment>));
}

const SheetStars = ({ count }) => (count ? <span style={{ color: "#f59e0b", whiteSpace: "nowrap" }}>{"★".repeat(count)}</span> : null);

// 보기 4개. 한 줄을 고르면 4칸을 같은 너비로 놓고, 긴 보기가 안 들어가는 문제만 ①② / ③④ 두 줄로 내려간다.
function SheetOptions({ options, words, oneRow }) {
  const text = { paddingLeft: "3px", fontSize: sheetFont(0.93), fontWeight: 700, color: "#334155" };
  const rowGap = "calc(1px + var(--p) / 4)";
  const show = (option, index) => <span key={option} style={oneRow ? { whiteSpace: "nowrap" } : undefined}>{toCircleNumber(index + 1)} {words[option].en}</span>;
  if (!oneRow) return <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", columnGap: "12px", rowGap, ...text }}>{options.map(show)}</div>;
  return (
    <div data-one-row="" style={{ display: "flex", flexWrap: "wrap", columnGap: "12px", rowGap, ...text }}>
      {[0, 2].map((start) => (
        <div key={start} style={{ flex: "1 1 calc(50% - 6px)", minWidth: "max-content", display: "grid", gridTemplateColumns: "1fr 1fr", columnGap: "12px" }}>
          {options.slice(start, start + 2).map((option, index) => show(option, start + index))}
        </div>
      ))}
    </div>
  );
}

function SheetQuestion({ row, words, settings, grow, picked, onPick, tools }) {
  const { item, no } = row;
  const word = words[item.w];
  const blank = getSheetBlanks(word)[item.ex];
  const isBank = item.type === "bank";
  const wrong = item.wrong === undefined ? "" : words[item.wrong].en;
  const info = (settings.showStar || settings.showExam) && (
    <span style={{ marginLeft: "auto", paddingLeft: "10px", textAlign: "right", flex: "none", maxWidth: "50%" }}>
      {settings.showStar && <SheetStars count={word.star} />}
      {settings.showExam && word.src.length > 0 && <span> {formatSheetSources(word.src)}</span>}
    </span>
  );
  const guide = (text) => <div style={{ display: "flex", color: "#1e3a8a", fontSize: sheetFont(0.86), fontWeight: 900 }}><span>{no}. {text}</span>{info}</div>;
  const sentence = (
    <div style={{ flex: isBank ? 1 : "none", minWidth: 0, background: "#f8fafc", border: "1px solid #e2e8f0", borderRadius: "8px", padding: "3px 9px", fontSize: sheetFont(1), fontWeight: 600, lineHeight: settings.testLine }}>
      <SheetSentence
        parts={blank.parts}
        render={(part) => (item.type === "replace" && wrong
          ? <span style={{ fontWeight: 900, textDecoration: "underline", textUnderlineOffset: "3px" }}>{part.first ? wrong[0].toUpperCase() + wrong.slice(1) : wrong}</span>
          : <span style={{ whiteSpace: "nowrap" }}>______</span>)}
      />
    </div>
  );
  return (
    <div
      data-question={no}
      onClick={onPick ? () => onPick(row) : undefined}
      style={{ ...SHEET_CARD, flex: `${grow ? 1 : 0} 0 auto`, padding: "calc(5px + var(--p)) 11px", gap: "calc(3px + var(--p) / 2)", background: "#ffffff", cursor: onPick ? "pointer" : undefined, outline: picked ? "3px solid #2563eb" : undefined }}
    >
      {picked && tools}
      {isBank ? (
        <div style={{ display: "flex", alignItems: "center", gap: "8px" }}>
          <span style={{ color: "#1e3a8a", fontSize: sheetFont(1), fontWeight: 900 }}>{no}.</span>
          {sentence}
          {info && <span style={{ color: "#1e3a8a", fontSize: sheetFont(0.86), fontWeight: 900, maxWidth: "30%" }}>{info}</span>}
        </div>
      ) : (
        <>
          {item.type === "choice" && guide("다음 글의 빈칸에 들어갈 말로 가장 적절한 것을 고르시오.")}
          {sentence}
          {item.type === "replace" && guide("밑줄 친 단어를 문맥상 가장 적절한 단어로 바꾸면?")}
          <SheetOptions options={item.options} words={words} oneRow={settings.optionRows === "one"} />
        </>
      )}
    </div>
  );
}

function SheetBankBox({ bank, words }) {
  return (
    <div style={{ flex: "none", marginBottom: "6px" }}>
      <div style={{ color: "#1e3a8a", fontSize: sheetFont(0.95), fontWeight: 900, margin: "1px 0 5px" }}>* 빈칸에 알맞은 단어를 보기에서 골라 쓰세요.</div>
      <div data-bank="" style={{ display: "grid", gridTemplateColumns: "repeat(5, minmax(0, 1fr))", gap: "calc(5px + var(--p) / 4) 8px", padding: "8px 12px", background: "#eff6ff", border: "1px solid #bfdbfe", borderRadius: "10px", color: "#1e3a8a", fontSize: sheetFont(0.95), fontWeight: 900 }}>
        {bank.map((index, position) => <span key={index}>{toCircleNumber(position + 1)} {words[index].en}</span>)}
      </div>
    </div>
  );
}

function SheetTestPage({ page, pageCount, dayText, metaText, words, settings, fit, picked, onPick, tools }) {
  // 보기 칸은 보기 선택형 문제 바로 위에 놓는다.
  const before = page.rows.filter((row) => row.item.type === "choice");
  const after = page.rows.filter((row) => row.item.type !== "choice");
  const question = (row) => <SheetQuestion key={row.no} row={row} words={words} settings={settings} picked={picked === row.no} onPick={onPick} tools={tools} />;
  const box = page.bank.length ? <SheetBankSlot key="bank" bank={page.bank} words={words} /> : null;
  const boxes = (
    <>
      {settings.showName && <SheetNameBox label="이름" width={190} />}
      {settings.showScore && page.no === 1 && <SheetNameBox label="점수" width={130} />}
    </>
  );
  return (
    <SheetFrame kind="test" title={settings.title} note={[dayText, settings.showPage && pageCount > 1 && `${page.no} / ${pageCount}쪽`].filter(Boolean).join(" · ")} metaText={metaText.join(" · ")} boxes={boxes} fit={fit} columns={1} top={before.length ? null : page.bank.length > 0 && <SheetBankBox bank={page.bank} words={words} />}>
      {[...before.map(question), before.length ? box : null, ...after.map(question)].filter(Boolean)}
    </SheetFrame>
  );
}

const SheetBankSlot = ({ bank, words }) => <SheetBankBox bank={bank} words={words} />;

function SheetAnswer({ row, words, settings, grow }) {
  const { item, no, bank } = row;
  const word = words[item.w];
  const blank = getSheetBlanks(word)[item.ex];
  const answerNo = item.type === "bank" ? bank.indexOf(item.w) : item.answer;
  const translation = word.tr[item.ex] || word.tr[0];
  return (
    <div data-answer={no} style={{ ...SHEET_CARD, flex: `${grow ? 1 : 0} 0 auto`, padding: "calc(4px + var(--p)) 12px", gap: "calc(1px + var(--p) / 2)", background: "#f8fafc", fontSize: sheetFont(1), fontWeight: 700, lineHeight: settings.answerLine }}>
      <div style={{ display: "flex", color: "#1e3a8a", fontWeight: 900, fontSize: sheetFont(1.06) }}>
        <span>{no}. {toCircleNumber(answerNo + 1)} {word.en} / {word.ko} {settings.answerStar && <SheetStars count={word.star} />}</span>
        {settings.answerExam && word.src.length > 0 && <span style={{ marginLeft: "auto", paddingLeft: "12px", flex: "none", maxWidth: "42%", textAlign: "right", fontSize: sheetFont(0.93) }}>{formatSheetSources(word.src)}</span>}
      </div>
      {item.type !== "bank" && settings.wrongMode !== "off" && (
        <div style={settings.wrongMode === "meaning" ? { display: "grid", gridTemplateColumns: "1fr 1fr", columnGap: "14px", color: "#475569" } : { color: "#475569" }}>
          {settings.wrongMode === "word" && "보기: "}
          {item.options.map((option, index) => (
            <span key={option} style={{ marginRight: settings.wrongMode === "word" ? "12px" : 0, whiteSpace: settings.wrongMode === "word" ? "nowrap" : "normal", display: settings.wrongMode === "word" ? "inline-block" : "block", ...(index === item.answer ? { color: "#1d4ed8", fontWeight: 900 } : null) }}>
              {toCircleNumber(index + 1)} {words[option].en}{settings.wrongMode === "meaning" && ` / ${getShortSheetMeaning(words[option].ko)}`}
            </span>
          ))}
        </div>
      )}
      <div style={{ color: "#92400e" }}>
        원문: <SheetSentence parts={blank.parts} render={(part) => <span style={{ textDecoration: "underline", textUnderlineOffset: "3px", fontWeight: 900 }}>{part.text}</span>} />
      </div>
      {settings.answerTranslation && translation && <div>해석: {translation}</div>}
    </div>
  );
}

function SheetAnswerPage({ rows, pageNo, pageCount, metaText, words, settings, fit }) {
  return (
    <SheetFrame kind="answer" title={settings.answerTitle} metaText={[...metaText, settings.showPage && pageCount > 1 && `${pageNo} / ${pageCount}쪽`].filter(Boolean).join(" · ")} fit={fit} columns={rows.length > 12 ? 2 : 1}>
      {rows.map((row) => <SheetAnswer key={row.no} row={row} words={words} settings={settings} />)}
    </SheetFrame>
  );
}

// ── A4에 맞추기 ──
// 숨겨 둔 쪽들의 글자 크기를 바꿔 보면서 모든 쪽이 A4 안에 들어가는 가장 큰 크기를 찾는다.
function measureSheetPages(pages, { wanted, max, fill }) {
  if (!pages.length || !pages[0].offsetWidth) return null;
  const parts = pages.map((page) => {
    const body = page.querySelector("[data-sheet-body]");
    return { page, body, content: body.firstElementChild, room: 0, count: page.querySelectorAll("[data-question], [data-answer]").length, columns: page.querySelectorAll("[data-sheet-content] > div:last-child > div").length };
  });
  const before = parts.map(({ page }) => [page.style.getPropertyValue("--f"), page.style.getPropertyValue("--p")]);
  parts.forEach((part) => {
    part.room = part.body.clientHeight;
    part.content.style.height = "auto";
    part.page.style.setProperty("--p", "0px");
  });
  const getHeight = (part, size) => {
    part.page.style.setProperty("--f", `${size}px`);
    return part.content.offsetHeight;
  };
  const limit = parts.reduce((best, part) => {
    if (getHeight(part, best) <= part.room) return best;
    let low = 40;
    let high = Math.round(best * 10);
    while (high - low > 1) {
      const middle = Math.floor((low + high) / 2);
      if (getHeight(part, middle / 10) <= part.room) low = middle;
      else high = middle;
    }
    return low / 10;
  }, max);
  const size = Math.min(limit, wanted);
  const result = parts.map((part) => {
    if (!fill) return { size, pad: 0, grow: false, fill: false };
    const lines = Math.ceil(part.count / Math.max(1, part.columns));
    const extra = (part.room - getHeight(part, size)) / Math.max(1, lines);
    // 문제가 적으면 칸을 끝없이 늘리지 않고, 조금 넓힌 뒤 문항 사이를 고르게 벌린다.
    return extra <= 64 ? { size, pad: 0, grow: true, fill: true } : { size, pad: 11, grow: false, fill: true };
  });
  parts.forEach((part, index) => {
    part.content.style.height = "100%";
    part.page.style.setProperty("--f", before[index][0]);
    part.page.style.setProperty("--p", before[index][1]);
  });
  return { limit, size, pages: result };
}

// ── 새로고침해도 남기기 (창을 닫으면 지워지는 sessionStorage) ──
const SHEET_STORAGE = "example-test-generator:v2:";

function prepareSheetStorage() {
  try {
    const closedKey = `${SHEET_STORAGE}closedAt`;
    const closedAt = Number(window.sessionStorage.getItem(closedKey));
    if (closedAt > 0 && Date.now() - closedAt > 30000 && !document.wasDiscarded) ["book", "work", "settings"].forEach((key) => window.sessionStorage.removeItem(SHEET_STORAGE + key));
    window.sessionStorage.removeItem(closedKey);
    window.addEventListener("pagehide", () => {
      try {
        window.sessionStorage.setItem(closedKey, String(Date.now()));
      } catch (error) {
        console.warn(error);
      }
    });
    window.addEventListener("pageshow", () => window.sessionStorage.removeItem(closedKey));
  } catch (error) {
    console.warn("저장 공간을 쓸 수 없습니다.", error);
  }
}
prepareSheetStorage();

function loadSheetValue(key) {
  try {
    return JSON.parse(window.sessionStorage.getItem(SHEET_STORAGE + key));
  } catch (error) {
    console.warn(error);
    return null;
  }
}

function saveSheetValue(key, value) {
  try {
    if (value === null) window.sessionStorage.removeItem(SHEET_STORAGE + key);
    else window.sessionStorage.setItem(SHEET_STORAGE + key, JSON.stringify(value));
    return true;
  } catch (error) {
    console.warn("자동 저장 실패", key, error);
    try {
      window.sessionStorage.removeItem(SHEET_STORAGE + key);
    } catch (removeError) {
      console.warn(removeError);
    }
    return false;
  }
}

function packSheetBook(book) {
  return { ...book, words: book.words.map((word) => [word.no, word.day, word.pos, word.star, word.en, word.ko, word.ex, word.tr, word.src]) };
}

function loadSheetBook() {
  const saved = loadSheetValue("book");
  if (!saved?.words?.length) return null;
  return { ...saved, words: saved.words.map(([no, day, pos, star, en, ko, ex, tr, src], i) => ({ i, no, day, pos, star, en, ko, ex, tr, src })) };
}

// ── 화면 부품 ──
const sheetButton = (active, extra) => cx("rounded-lg border px-1 py-[5px] text-center text-[13px] font-bold whitespace-nowrap transition disabled:cursor-not-allowed disabled:opacity-40", active ? "border-blue-600 bg-blue-600 text-white" : "border-slate-200 bg-white text-slate-900 hover:bg-slate-50", extra);

function SheetCard({ title, side, children, className }) {
  return (
    <section className={cx("rounded-xl border border-slate-200 bg-white px-[11px] py-2", className)}>
      <div className="mb-[7px] flex items-center justify-between text-[14px] font-black leading-5">
        <span>{title}</span>
        {side}
      </div>
      {children}
    </section>
  );
}

// 숫자 칸. 적는 동안에는 비워 둘 수 있고, Enter를 치면 onEnter를 부른다.
function SheetNumber({ label, value, onChange, onEnter, min = 0, max = 999, decimal = false, className }) {
  const [draft, setDraft] = useState(null);
  const toValue = (text) => {
    const number = Number(String(text).replace(decimal ? /[^\d.]/g : /\D/g, ""));
    return Number.isFinite(number) ? number : min;
  };
  const commit = () => {
    if (draft === null) return;
    onChange(clamp(toValue(draft), min, max));
    setDraft(null);
  };
  return (
    <input
      aria-label={label}
      inputMode={decimal ? "decimal" : "numeric"}
      value={draft ?? String(value)}
      onFocus={(event) => event.target.select()}
      onChange={(event) => {
        const text = event.target.value.replace(decimal ? /[^\d.]/g : /\D/g, "").slice(0, 5);
        setDraft(text);
        if (!decimal && (text === "" ? min === 0 : Number(text) >= min)) onChange(clamp(Number(text), min, max));
      }}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.key !== "Enter" || event.nativeEvent.isComposing) return;
        commit();
        if (onEnter) onEnter();
      }}
      className={cx("rounded-lg border border-slate-300 bg-white py-1 text-center text-[13.5px] font-black outline-none focus:border-blue-600", className)}
    />
  );
}

function SheetToggle({ label, checked, onChange }) {
  return (
    <button type="button" role="switch" aria-checked={checked} aria-label={label} onClick={() => onChange(!checked)} className="flex w-full items-center justify-between py-[1px] text-[13px] font-bold">
      <span>{label}</span>
      <span className={cx("relative h-[19px] w-[34px] rounded-full transition", checked ? "bg-blue-600" : "bg-slate-300")}>
        <span className={cx("absolute top-[2px] h-[15px] w-[15px] rounded-full bg-white transition-all", checked ? "left-[17px]" : "left-[2px]")} />
      </span>
    </button>
  );
}

function SheetStepper({ label, value, step, min, max, onChange }) {
  const move = (direction) => onChange(clamp(Math.round((value + step * direction) * 100) / 100, min, max));
  return (
    <div className="flex items-center justify-between py-[1px] text-[13px] font-bold">
      <span>{label}</span>
      <span className="flex items-center gap-1">
        <button type="button" aria-label={`${label} 줄이기`} disabled={value <= min} onClick={() => move(-1)} className={sheetButton(false, "!w-7 !py-[1px]")}>-</button>
        <SheetNumber label={label} decimal value={value} min={min} max={max} onChange={onChange} className="w-[46px] !py-[2px]" />
        <button type="button" aria-label={`${label} 늘리기`} disabled={value >= max} onClick={() => move(1)} className={sheetButton(false, "!w-7 !py-[1px]")}>+</button>
      </span>
    </div>
  );
}

function SheetUpload({ busy, error, onFile }) {
  const [over, setOver] = useState(false);
  const inputRef = useRef(null);
  const notes = [
    ["꼭 있어야 하는 칸", "번호, DAY, 단어, 뜻, 예문, 해석", "text-blue-700"],
    ["있으면 조건으로 쓰는 칸", "중요도, 출제 학교", "text-amber-700"],
    ["올리고 나면", "문제 만들기 화면으로 바로 넘어갑니다", "text-green-700"],
  ];
  return (
    <div className="flex min-h-0 flex-1 flex-col gap-[22px] bg-[#eef2f7] px-[70px] py-[60px]">
      <div
        onDragOver={(event) => {
          event.preventDefault();
          setOver(true);
        }}
        onDragLeave={() => setOver(false)}
        onDrop={(event) => {
          event.preventDefault();
          setOver(false);
          onFile(event.dataTransfer.files?.[0]);
        }}
        className={cx("flex min-h-[420px] flex-1 flex-col items-center justify-center gap-6 rounded-[28px] border-[3px] border-dashed", over ? "border-blue-600 bg-blue-50" : "border-blue-300 bg-white")}
      >
        {busy ? <Loader2 className="h-24 w-24 animate-spin text-blue-600" /> : <Upload className="h-24 w-24 text-blue-600" />}
        <p className="text-[52px] font-black leading-none">{busy ? "엑셀을 읽는 중입니다" : "예문 엑셀 올리기"}</p>
        <p className={cx("text-[25px] font-bold", error ? "text-red-600" : "text-slate-600")}>{error || "파일을 여기에 끌어다 놓거나 버튼을 누르세요"}</p>
        <button type="button" disabled={busy} onClick={() => inputRef.current?.click()} className="rounded-2xl bg-blue-600 px-[90px] py-5 text-[28px] font-black text-white hover:bg-blue-700 disabled:opacity-50">파일 선택</button>
        <input ref={inputRef} type="file" accept=".xlsx,.xls,.xlsm" data-sheet-file="" className="hidden" onChange={(event) => {
          onFile(event.target.files?.[0]);
          event.target.value = "";
        }} />
      </div>
      <div className="grid grid-cols-3 gap-4">
        {notes.map(([title, text, color]) => (
          <div key={title} className="rounded-2xl border border-slate-200 bg-white px-6 py-5">
            <p className={cx("text-[24px] font-black", color)}>{title}</p>
            <p className="mt-2 text-[20px] font-bold text-slate-700">{text}</p>
          </div>
        ))}
      </div>
    </div>
  );
}

function SheetSchoolPicker({ schools, selected, onChange, onClose }) {
  return (
    <>
      <div className="fixed inset-0 z-40" onClick={onClose} />
      <div role="dialog" aria-label="대학 고르기" className="fixed bottom-4 left-[352px] z-50 w-[640px] max-w-[calc(100vw-370px)] rounded-2xl border border-slate-300 bg-white p-4 shadow-2xl">
        <div className="mb-3 flex items-center gap-2">
          <p className="flex-1 text-[16px] font-black">대학 고르기 <span className="text-[13px] text-blue-700">{selected.length ? `${selected.length}곳 골랐습니다` : "전체"}</span></p>
          <button type="button" onClick={() => onChange([])} className={sheetButton(!selected.length, "!px-4")}>전체</button>
          <button type="button" onClick={onClose} className={sheetButton(false, "!px-4")}>닫기</button>
        </div>
        <div className="grid grid-cols-5 gap-[6px]">
          {schools.map(([school, count]) => {
            const active = selected.includes(school);
            return (
              <button key={school} type="button" aria-pressed={active} onClick={() => onChange(active ? selected.filter((name) => name !== school) : [...selected, school])} className={sheetButton(active, "truncate")}>
                {school} <span className={active ? "text-blue-100" : "text-slate-400"}>{count}</span>
              </button>
            );
          })}
        </div>
      </div>
    </>
  );
}

// 왼쪽: 조건
function SheetLeft({ book, info, cond, setCond, pool, rangeWords, pickMode, setPickMode, split, setSplit, counts, setCounts, plan, setPlan, extraOpen, setExtraOpen, chosenCount, total, pageCount, onMake, onFile, notify }) {
  const fileRef = useRef(null);
  const planRef = useRef(null);
  const [schoolOpen, setSchoolOpen] = useState(false);
  const change = (patch) => setCond((prev) => ({ ...prev, ...patch }));
  const toggle = (key, value) => setCond((prev) => ({ ...prev, [key]: prev[key].includes(value) ? prev[key].filter((item) => item !== value) : [...prev[key], value] }));
  const allDays = info.days.length > 0 && info.days.every((day) => cond.days.includes(day));
  const summary = getSheetSummary(cond, info);
  const examOff = !book.hasExam || !cond.examOnly;

  const changePageCount = (id, value, pageIndex) => {
    const page = plan[pageIndex];
    const room = SHEET_PAGE_MAX - (getSheetTotal(page) - page[id]);
    if (value > room) notify(`한 쪽에는 ${SHEET_PAGE_MAX}문제까지 넣을 수 있습니다`);
    setPlan((prev) => prev.map((item, index) => (index === pageIndex ? { ...item, [id]: Math.min(value, room) } : item)));
  };
  // 적어 둔 쪽은 그대로 두고, 늘어난 쪽은 0으로 비워 둔다.
  const changePlanSize = (size) => {
    setPlan((prev) => Array.from({ length: Math.min(size, SHEET_PLAN_MAX) }, (_, index) => prev[index] || SHEET_EMPTY_COUNTS));
    if (size > plan.length) window.setTimeout(() => planRef.current?.scrollTo({ top: planRef.current.scrollHeight }), 0);
  };
  const resetExtra = () => change({ stars: [], examOnly: false, yearFrom: 0, yearTo: 0, schools: [], minCount: 1 });
  const resetCounts = () => {
    setCounts(SHEET_EMPTY_COUNTS);
    setPlan([SHEET_EMPTY_COUNTS]);
  };
  const totalText = pickMode === "pick"
    ? chosenCount === total ? (total ? `고른 ${chosenCount}개 모두 배정 · A4 ${pageCount}쪽` : "단어를 고르고 문제 수를 적어 주세요") : `고른 단어 ${chosenCount}개 · 문제 수 ${total}개`
    : total ? `총 ${total}문제 · A4 ${pageCount}쪽` : "문제 수를 적어 주세요";
  const isMismatch = pickMode === "pick" && chosenCount !== total;

  return (
    <aside className="flex w-[344px] shrink-0 flex-col gap-[6px] overflow-y-auto border-r border-slate-200 bg-white p-[10px]">
      <div className="flex shrink-0 items-center gap-2 rounded-xl border border-green-200 bg-green-50 px-[11px] py-[5px]">
        <div className="min-w-0 flex-1 text-[13px] font-bold leading-[1.4]">
          <p className="truncate" title={book.fileName}>{book.fileName}</p>
          <p className="text-[12px] text-green-700">{book.words.length.toLocaleString()}단어 · DAY {info.days[0]}~{info.days.at(-1)}</p>
        </div>
        <button type="button" onClick={() => fileRef.current?.click()} className={sheetButton(false, "!px-[9px] !py-[3px]")}>바꾸기</button>
        <input ref={fileRef} type="file" accept=".xlsx,.xls,.xlsm" data-sheet-file="" className="hidden" onChange={(event) => {
          onFile(event.target.files?.[0]);
          event.target.value = "";
        }} />
      </div>

      <SheetCard title="1. DAY" className="flex min-h-[122px] flex-[0_1_auto] flex-col" side={<button type="button" onClick={() => change({ days: allDays ? [] : info.days })} className="text-[12px] font-bold text-blue-700 hover:underline">{allDays ? "전체 해제" : "전체 선택"}</button>}>
        <div className="grid min-h-[31px] flex-[0_1_175px] grid-cols-8 gap-[5px] overflow-y-auto" style={{ gridAutoRows: "31px" }}>
          {info.days.map((day) => <button key={day} type="button" aria-label={`DAY ${day}`} aria-pressed={cond.days.includes(day)} onClick={() => toggle("days", day)} className={sheetButton(cond.days.includes(day), "!p-0")}>{day}</button>)}
        </div>
        <div className="mt-[7px] flex shrink-0 items-center gap-[6px] text-[13px] font-bold">
          <span>각 DAY</span>
          <SheetNumber label="시작 번호" value={cond.from} min={1} max={info.maxPos} onChange={(from) => change({ from })} onEnter={onMake} className="w-[52px]" />
          <span>번 ~</span>
          <SheetNumber label="끝 번호" value={cond.to} min={1} max={info.maxPos} onChange={(to) => change({ to })} onEnter={onMake} className="w-[52px]" />
          <span>번</span>
          <button type="button" onClick={() => change({ from: 1, to: info.maxPos })} className={sheetButton(cond.from === 1 && cond.to === info.maxPos, "ml-auto !px-3 !py-1")}>전체</button>
        </div>
      </SheetCard>

      <SheetCard title="2. 단어 정하기" className="shrink-0" side={<span className="text-[13px] font-bold text-blue-700">고를 수 있는 단어 <b className="text-[16px]">{pool.length.toLocaleString()}</b>개</span>}>
        <div className="grid grid-cols-2 gap-[5px]">
          {[["random", "랜덤"], ["pick", "직접 고르기"]].map(([id, label]) => <button key={id} type="button" aria-pressed={pickMode === id} onClick={() => setPickMode(id)} className={sheetButton(pickMode === id)}>{label}</button>)}
        </div>
      </SheetCard>

      <SheetCard title="3. 유형별 출제 설정" className="shrink-0" side={<button type="button" onClick={resetCounts} className={sheetButton(false, "!px-[10px] !py-[2px] !text-[12px]")}>초기화</button>}>
        <div className="mb-[7px] flex items-center gap-[6px] text-[13px] font-bold">
          <span className="mr-1">쪽 나누기</span>
          {[["auto", "자동"], ["manual", "직접"]].map(([id, label]) => <button key={id} type="button" aria-pressed={split === id} onClick={() => setSplit(id)} className={sheetButton(split === id, "flex-1")}>{label}</button>)}
        </div>
        {split === "manual" ? (
          <>
            <div className="mb-[6px] flex items-center gap-[5px] text-[13px] font-bold">
              <span className="mr-[22px] shrink-0">쪽 수</span>
              {(plan.length <= 4 ? [1, 2, 3, 4] : [1, 2, 3, plan.length]).map((count) => <button key={count} type="button" aria-label={`${count}쪽으로`} aria-pressed={plan.length === count} onClick={() => changePlanSize(count)} className={sheetButton(plan.length === count, "flex-1 !px-0 !py-[3px]")}>{count}</button>)}
              <button type="button" aria-label="쪽 추가" disabled={plan.length >= SHEET_PLAN_MAX} onClick={() => changePlanSize(plan.length + 1)} className={sheetButton(false, "flex-1 !px-0 !py-[3px] !text-blue-700 disabled:opacity-40")}>+</button>
            </div>
            <div className="overflow-hidden rounded-lg border border-slate-200">
              <div className="grid grid-cols-[34px_1fr_1fr_1fr_52px] bg-slate-100 py-[3px] text-center text-[11.5px] font-black text-slate-600"><span /><span>4지선다</span><span>보기 선택</span><span>문맥 교체</span><span>합계</span></div>
              <div ref={planRef} className="max-h-[128px] overflow-y-auto">
                {plan.map((page, index) => {
                  const sum = getSheetTotal(page);
                  return (
                    <div key={index} className="grid h-8 grid-cols-[34px_1fr_1fr_1fr_52px] items-center border-t border-slate-200 text-center text-[13px] font-bold">
                      <span className="font-black">{index + 1}쪽</span>
                      {SHEET_TYPES.map(({ id, label }) => <span key={id} className="px-[5px]"><SheetNumber label={`${index + 1}쪽 ${label} 문제 수`} value={page[id]} max={99} onChange={(value) => changePageCount(id, value, index)} onEnter={onMake} className={cx("w-full !py-[2px]", page[id] > 0 ? "!border-blue-600 !text-blue-700" : "!text-slate-400")} /></span>)}
                      <span className={cx("whitespace-nowrap text-[12px]", sum === SHEET_PAGE_MAX ? "font-black text-blue-700" : "text-slate-500")}>{sum} / {SHEET_PAGE_MAX}</span>
                    </div>
                  );
                })}
              </div>
            </div>
          </>
        ) : (
          <div className="grid gap-[5px]">
            {SHEET_TYPES.map(({ id, label }) => (
              <div key={id} className="flex items-center justify-between text-[13px] font-bold">
                <span className={counts[id] ? "text-blue-700" : ""}>{label}</span>
                <SheetNumber label={`${label} 문제 수`} value={counts[id]} max={SHEET_TYPE_MAX} onChange={(value) => setCounts((prev) => ({ ...prev, [id]: value }))} onEnter={onMake} className={cx("w-[58px]", counts[id] > 0 && "!border-blue-600")} />
              </div>
            ))}
          </div>
        )}
        <p className={cx("mt-[7px] rounded-lg border py-[5px] text-center text-[13px] font-bold", isMismatch ? "border-amber-300 bg-amber-50 text-amber-800" : "border-blue-200 bg-blue-50 text-blue-700")}>{totalText}</p>
      </SheetCard>

      <SheetCard title="4. 난이도" className="shrink-0">
        <div className="grid grid-cols-4 gap-[5px]">
          {SHEET_LEVELS.map(([id, label]) => <button key={id} type="button" aria-pressed={cond.level === id} onClick={() => change({ level: id })} className={sheetButton(cond.level === id)}>{label}</button>)}
        </div>
      </SheetCard>

      <section className={cx("shrink-0 rounded-xl border bg-white px-[11px] py-2", extraOpen || summary ? "border-blue-300" : "border-slate-200")}>
        <div className="flex items-center gap-2">
          <button type="button" aria-expanded={extraOpen} onClick={() => setExtraOpen(!extraOpen)} className="flex min-w-0 flex-1 items-center gap-1 text-[14px] font-black leading-5">
            <span className="shrink-0">5. 추가 조건</span>
            <span className="shrink-0 text-[12.5px] font-bold text-slate-500">(선택)</span>
            <span title={summary} className={cx("ml-auto truncate text-[12px] font-bold", summary ? "text-blue-700" : "text-slate-500")}>{extraOpen ? "" : summary || "중요도 · 기출"}</span>
            <span className={cx("shrink-0 pl-2 text-[12px] font-bold", extraOpen ? "text-blue-700" : "text-slate-500")}>{extraOpen ? "접기 ▴" : "펼치기 ▾"}</span>
          </button>
          {(extraOpen || summary) && <button type="button" aria-label="추가 조건 초기화" onClick={resetExtra} className={sheetButton(false, "shrink-0 !px-[10px] !py-0 !text-[12px] leading-[18px]")}>초기화</button>}
        </div>
        {extraOpen && (
          <div className="mt-[7px] grid gap-[6px] text-[13px] font-bold">
            <div className={cx("flex items-center gap-[6px]", !book.hasStar && "opacity-40")}>
              <span className="w-10 shrink-0">중요도</span>
              {[3, 2, 1].map((star) => (
                <button key={star} type="button" disabled={!book.hasStar} aria-label={`중요도 별 ${star}개`} aria-pressed={cond.stars.includes(star)} onClick={() => toggle("stars", star)} className={sheetButton(cond.stars.includes(star), "flex-1")}>
                  <span className={cond.stars.includes(star) ? "text-yellow-300" : "text-amber-500"}>{"★".repeat(star)}</span> {rangeWords.filter((word) => word.star === star).length.toLocaleString()}
                </button>
              ))}
            </div>
            <div className={cx("flex items-center gap-[6px]", !book.hasExam && "opacity-40")}>
              <span className="w-10 shrink-0">기출</span>
              {[[false, "전체 단어"], [true, "기출 단어만"]].map(([value, label]) => <button key={label} type="button" disabled={!book.hasExam} aria-pressed={cond.examOnly === value} onClick={() => change({ examOnly: value })} className={sheetButton(cond.examOnly === value, "flex-1")}>{label}</button>)}
            </div>
            <fieldset disabled={examOff} className={cx("grid min-w-0 gap-[6px]", examOff && "opacity-40")}>
              <div className="flex items-center gap-[6px]">
                <span className="w-10 shrink-0">연도</span>
                <SheetNumber label="시작 연도" value={cond.yearFrom || info.yearFrom} min={info.yearFrom} max={info.yearTo} onChange={(yearFrom) => change({ yearFrom })} className="w-[54px]" />
                <span>~</span>
                <SheetNumber label="끝 연도" value={cond.yearTo || info.yearTo} min={info.yearFrom} max={info.yearTo} onChange={(yearTo) => change({ yearTo })} className="w-[54px]" />
                <span className="ml-1 shrink-0">대학</span>
                <button type="button" onClick={() => setSchoolOpen(true)} className={sheetButton(false, cx("min-w-0 flex-1 truncate", cond.schools.length && "!border-blue-600 !text-blue-700"))}>{cond.schools.length ? (cond.schools.length === 1 ? cond.schools[0] : `${cond.schools.length}곳`) : `전체 ${info.schools.length}곳`} ▾</button>
              </div>
              <div className="flex items-center gap-[6px]">
                <span className="w-10 shrink-0">횟수</span>
                {[1, 2, 3].map((value) => <button key={value} type="button" aria-pressed={cond.minCount === value} onClick={() => change({ minCount: value })} className={sheetButton(cond.minCount === value, "flex-1")}>{value}번 이상</button>)}
              </div>
            </fieldset>
          </div>
        )}
      </section>

      <button type="button" onClick={onMake} className="sticky bottom-0 mt-auto shrink-0 rounded-[10px] bg-slate-900 py-[11px] text-[16px] font-black text-white hover:bg-slate-800">{pickMode === "pick" ? `고른 ${chosenCount}개로 만들기` : "만들기"}</button>
      {schoolOpen && <SheetSchoolPicker schools={info.schools} selected={cond.schools} onChange={(schools) => change({ schools })} onClose={() => setSchoolOpen(false)} />}
    </aside>
  );
}

// 가운데: 직접 고르기 단어 목록. 보이는 줄만 그려서 6,000단어도 느려지지 않는다.
const SHEET_ROW_HEIGHT = 35;

function SheetWordList({ words, pool, chosen, setChosen, hasExam, hasStar, onBack }) {
  const [search, setSearch] = useState("");
  const [sort, setSort] = useState("day");
  const [onlyChosen, setOnlyChosen] = useState(false);
  const [view, setView] = useState({ top: 0, height: 900 });
  const boxRef = useRef(null);
  const chosenSet = useMemo(() => new Set(chosen), [chosen]);

  const list = useMemo(() => {
    const text = search.trim().toLowerCase();
    const base = onlyChosen ? words.filter((word) => chosenSet.has(word.i)) : pool;
    const found = text ? base.filter((word) => word.en.toLowerCase().includes(text) || word.ko.includes(text)) : [...base];
    const order = {
      star: (a, b) => b.star - a.star,
      count: (a, b) => b.src.length - a.src.length,
      recent: (a, b) => (b.src[0]?.[1] || 0) - (a.src[0]?.[1] || 0),
      abc: (a, b) => a.en.localeCompare(b.en),
    }[sort];
    return order ? found.sort(order) : found;
  }, [words, pool, search, sort, onlyChosen, chosenSet]);

  useEffect(() => {
    const box = boxRef.current;
    if (!box) return undefined;
    const update = () => setView((prev) => (prev.height === box.clientHeight ? prev : { ...prev, height: box.clientHeight }));
    update();
    const observer = new ResizeObserver(update);
    observer.observe(box);
    return () => observer.disconnect();
  }, []);

  const start = Math.max(0, Math.min(Math.floor(view.top / SHEET_ROW_HEIGHT) - 8, list.length - 1));
  const end = Math.min(list.length, start + Math.ceil(view.height / SHEET_ROW_HEIGHT) + 16);
  const usable = list.filter(canMakeSheetBlank);
  const toggle = (index) => setChosen((prev) => (prev.includes(index) ? prev.filter((item) => item !== index) : [...prev, index]));
  const grid = { display: "grid", gridTemplateColumns: "42px 54px 78px 150px minmax(0, 1fr) minmax(0, 2fr) minmax(0, 1.1fr)", height: SHEET_ROW_HEIGHT, alignItems: "center" };
  const button = "rounded-[9px] border border-slate-300 bg-white px-[15px] py-[7px] text-[13px] font-bold whitespace-nowrap hover:bg-slate-50";

  return (
    <main className="flex min-w-0 flex-1 flex-col px-[14px] py-[10px]">
      <div className="mb-[9px] flex items-center gap-2">
        <p className="mr-1 whitespace-nowrap text-[16px] font-black">{onlyChosen ? "고른 단어" : "조건에 맞는 단어"} {list.length.toLocaleString()}개</p>
        <button type="button" aria-pressed={onlyChosen} title="고른 단어만 보기" onClick={() => setOnlyChosen(!onlyChosen)} className={cx(button, "!border-blue-600 !text-blue-700", onlyChosen && "!bg-blue-100")}>{chosen.length.toLocaleString()}개 골랐습니다{onlyChosen ? " · 전체 보기" : ""}</button>
        <button type="button" onClick={() => setChosen((prev) => [...new Set([...prev, ...usable.map((word) => word.i)])])} className={button}>전체 체크</button>
        <button type="button" onClick={() => {
          setChosen([]);
          setOnlyChosen(false);
        }} className={button}>전체 해제</button>
        <span className="flex-1" />
        <input aria-label="단어 찾기" placeholder="단어 찾기" value={search} onChange={(event) => {
          setSearch(event.target.value);
          if (boxRef.current) boxRef.current.scrollTop = 0;
        }} className={cx(button, "w-[230px] outline-none focus:border-blue-600")} />
        <select aria-label="정렬" value={sort} onChange={(event) => setSort(event.target.value)} className={button}>
          {SHEET_SORTS.filter(([id]) => (id !== "star" || hasStar) && ((id !== "count" && id !== "recent") || hasExam)).map(([id, label]) => <option key={id} value={id}>{label}</option>)}
        </select>
        {onBack && <button type="button" onClick={onBack} className={cx(button, "!border-blue-600 !bg-blue-600 !text-white")}>시험지 보기</button>}
      </div>
      <div className="flex min-h-0 flex-1 flex-col overflow-hidden rounded-xl border border-slate-200 bg-white">
        <div ref={boxRef} data-word-list="" onScroll={(event) => {
          const { scrollTop } = event.currentTarget;
          setView((prev) => ({ ...prev, top: scrollTop }));
        }} className="min-h-0 flex-1 overflow-y-scroll">
          <div style={grid} className="sticky top-0 z-10 border-b border-slate-200 bg-slate-100 text-[13px] font-black [&>span]:px-[10px]">
            <span /><span>DAY</span><span>중요도</span><span>단어</span><span>뜻</span><span>예문</span><span>기출</span>
          </div>
          {!list.length && <p className="p-10 text-center text-[15px] font-bold text-slate-500">{pool.length || onlyChosen ? "찾는 단어가 없습니다" : "DAY를 먼저 골라 주세요"}</p>}
          <div style={{ height: list.length * SHEET_ROW_HEIGHT, paddingTop: start * SHEET_ROW_HEIGHT, boxSizing: "border-box" }}>
            {list.slice(start, end).map((word) => {
              const active = chosenSet.has(word.i);
              const ready = canMakeSheetBlank(word);
              return (
                <div key={word.i} data-word={word.en} role="checkbox" aria-checked={active} aria-disabled={!ready} tabIndex={-1} onClick={() => ready && toggle(word.i)} style={grid} className={cx("border-b border-slate-200 text-[13px] font-semibold [&>span]:truncate [&>span]:px-[10px]", active && "bg-blue-50", ready ? "cursor-pointer" : "opacity-50")}>
                  <span><i className={cx("flex h-[18px] w-[18px] items-center justify-center rounded-[5px] border-[1.5px]", active ? "border-blue-600 bg-blue-600 text-white" : "border-slate-400 bg-white")}>{active && <Check className="h-3.5 w-3.5" strokeWidth={4} />}</i></span>
                  <span>{word.day}</span>
                  <span className="text-amber-500">{"★".repeat(word.star)}</span>
                  <span className="text-[15px] font-black text-blue-700" title={word.en}>{word.en}</span>
                  <span title={word.ko}>{word.ko}</span>
                  <span title={word.ex.join("\n")}>{ready ? word.ex[0] : "빈칸 만들기 불가"}{word.ex.length > 1 && <b className="ml-2 text-slate-400">+{word.ex.length - 1}</b>}</span>
                  <span className="font-bold text-blue-900" title={formatSheetSources(word.src, 99)}>{formatSheetSources(word.src, 99)}</span>
                </div>
              );
            })}
          </div>
        </div>
      </div>
    </main>
  );
}

// 오른쪽: 출력 설정
function SheetRight({ settings, setSettings, layout, total, answerPageCount }) {
  const change = (patch) => setSettings((prev) => ({ ...prev, ...patch }));
  const sizeKey = settings.fit ? "testFitSize" : "testSize";
  const answerKey = settings.fit ? "answerFitSize" : "answerSize";
  const round = (value) => Math.round(value * 10) / 10;
  const testValue = round(layout.test?.size ?? settings.testSize);
  const answerValue = round(layout.answer?.size ?? settings.answerSize);
  const least = total ? Math.ceil(total / SHEET_ANSWER_PAGE_MAX) : 1;
  const plusActive = settings.answerPages > 4;
  const toggles = (list) => list.map(([key, label]) => <SheetToggle key={key} label={label} checked={settings[key]} onChange={(value) => change({ [key]: value })} />);
  const field = "w-full rounded-lg border border-slate-300 px-[9px] py-[6px] text-[13px] font-bold outline-none focus:border-blue-600";
  return (
    <aside className="flex w-[276px] shrink-0 flex-col gap-[5px] overflow-y-auto border-l border-slate-200 bg-white px-[10px] py-[7px] [&>section]:py-[6px]">
      <SheetCard title="제목">
        <input aria-label="시험지 제목" value={settings.title} onChange={(event) => change({ title: event.target.value })} className={field} />
        <input aria-label="정답지 제목" value={settings.answerTitle} onChange={(event) => change({ answerTitle: event.target.value })} className={cx(field, "mt-[6px]")} />
      </SheetCard>
      <SheetCard title="정답지 설정">
        <p className="mb-1 text-[12px] font-bold text-slate-500">정답지 쪽 수</p>
        <button type="button" aria-pressed={!settings.answerPages} onClick={() => change({ answerPages: 0 })} className={sheetButton(!settings.answerPages, "mb-[5px] w-full")}>시험지와 같게</button>
        <div className="grid grid-cols-5 gap-[5px]">
          {[1, 2, 3, 4].map((count) => <button key={count} type="button" aria-label={`정답지 ${count}쪽`} aria-pressed={settings.answerPages === count} disabled={count < least || (total > 0 && count > total)} onClick={() => change({ answerPages: count })} className={sheetButton(settings.answerPages === count)}>{count}</button>)}
          <button type="button" aria-label="정답지 쪽 더하기" disabled={(settings.answerPages || answerPageCount || 1) >= Math.max(5, Math.min(30, total))} onClick={() => change({ answerPages: Math.max(5, least, settings.answerPages + 1) })} className={sheetButton(plusActive)}>{plusActive ? `${settings.answerPages}+` : "+"}</button>
        </div>
        <p className="mb-1 mt-[9px] text-[12px] font-bold text-slate-500">오답 표시</p>
        <div className="grid grid-cols-[1fr_1.1fr_1.4fr] gap-[5px]">
          {[["off", "끄기"], ["word", "단어만"], ["meaning", "단어 + 뜻"]].map(([id, label]) => <button key={id} type="button" aria-pressed={settings.wrongMode === id} onClick={() => change({ wrongMode: id })} className={sheetButton(settings.wrongMode === id)}>{label}</button>)}
        </div>
      </SheetCard>
      <SheetCard title="시험지 표시">{toggles([["showName", "이름 칸"], ["showScore", "점수 칸"], ["showStar", "중요도 ★"], ["showExam", "기출 정보"], ["showDate", "날짜"], ["showDay", "DAY"], ["showPage", "쪽수"], ["showCount", "문제 수"]])}
        <div className="flex items-center justify-between pt-[2px] text-[13px] font-bold">
          <span>보기 배치</span>
          <span className="flex gap-1">
            {[["two", "두 줄"], ["one", "한 줄"]].map(([id, label]) => <button key={id} type="button" aria-label={`보기 ${label}`} aria-pressed={settings.optionRows === id} onClick={() => change({ optionRows: id })} className={sheetButton(settings.optionRows === id, "!px-3 !py-[2px]")}>{label}</button>)}
          </span>
        </div>
      </SheetCard>
      <SheetCard title="정답지 표시">{toggles([["answerStar", "중요도 ★"], ["answerExam", "기출 정보"], ["answerTranslation", "해석"]])}</SheetCard>
      <SheetCard title="글자 크기 · 간격">
        <SheetStepper label="시험지 글자" value={testValue} step={0.5} min={8} max={Math.max(8, round(Math.min(20, layout.test?.limit ?? 20)))} onChange={(value) => change({ [sizeKey]: value })} />
        <SheetStepper label="시험지 줄 간격" value={settings.testLine} step={0.1} min={1} max={2.2} onChange={(value) => change({ testLine: value })} />
        <SheetStepper label="정답지 글자" value={answerValue} step={0.5} min={6} max={Math.max(6, round(Math.min(20, layout.answer?.limit ?? 20)))} onChange={(value) => change({ [answerKey]: value })} />
        <SheetStepper label="정답지 줄 간격" value={settings.answerLine} step={0.1} min={1} max={2.2} onChange={(value) => change({ answerLine: value })} />
      </SheetCard>
    </aside>
  );
}

function SheetPager({ label, page, count, onMove }) {
  const button = "px-2 pb-1 text-[28px] font-black leading-[26px] hover:text-blue-700 disabled:opacity-25";
  return (
    <div className="mb-[4px] flex h-[30px] items-center justify-center whitespace-nowrap text-[15px] font-black text-slate-700">
      <button type="button" aria-label={`${label} 이전 쪽`} disabled={page <= 0} onClick={() => onMove(page - 1)} className={button}>‹</button>
      <span>{label} {page + 1} / {count}쪽</span>
      <button type="button" aria-label={`${label} 다음 쪽`} disabled={page >= count - 1} onClick={() => onMove(page + 1)} className={button}>›</button>
    </div>
  );
}

// 시험지와 정답지를 같이 넘기는 가운데 큰 버튼
function SheetPagerBoth({ page, count, onMove }) {
  const button = "h-full px-4 pb-1 text-[30px] font-black leading-[26px] hover:bg-blue-700 disabled:cursor-not-allowed disabled:opacity-40";
  return (
    <div className="absolute left-1/2 top-[7px] z-10 flex h-[32px] -translate-x-1/2 items-center overflow-hidden whitespace-nowrap rounded-full bg-blue-600 text-white shadow-md">
      <button type="button" aria-label="둘 다 이전 쪽" title="시험지와 정답지를 같이 넘깁니다" disabled={page <= 0} onClick={() => onMove(page - 1)} className={button}>‹</button>
      <span className="text-[18px] font-black">{page + 1} / {count}쪽</span>
      <button type="button" aria-label="둘 다 다음 쪽" title="시험지와 정답지를 같이 넘깁니다" disabled={page >= count - 1} onClick={() => onMove(page + 1)} className={button}>›</button>
    </div>
  );
}

function ExampleTestPanel({ onSwitchMode }) {
  const [book, setBook] = useState(loadSheetBook);
  const [saved] = useState(() => {
    const work = loadSheetValue("work");
    return book ? work || {} : {};
  });
  const [settings, setSettings] = useState(() => ({ ...SHEET_DEFAULT_SETTINGS, ...loadSheetValue("settings") }));
  const [cond, setCond] = useState(() => ({ ...SHEET_DEFAULT_COND, ...saved.cond }));
  const [pickMode, setPickMode] = useState(saved.pickMode || "random");
  const [split, setSplit] = useState(saved.split || "auto");
  const [counts, setCounts] = useState(saved.counts || SHEET_EMPTY_COUNTS);
  const [plan, setPlan] = useState(saved.plan || [SHEET_EMPTY_COUNTS]);
  const [extraOpen, setExtraOpen] = useState(Boolean(saved.extraOpen));
  const [chosen, setChosen] = useState(saved.chosen || []);
  const [exam, setExam] = useState(saved.exam || null);
  const [showList, setShowList] = useState(Boolean(saved.showList));
  const [testPage, setTestPage] = useState(0);
  const [answerPage, setAnswerPage] = useState(0);
  const [picked, setPicked] = useState(0);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [toast, setToast] = useState("");
  const [confirmOpen, setConfirmOpen] = useState(false);
  const [layout, setLayout] = useState({});
  const [printKind, setPrintKind] = useState("");
  const [box, setBox] = useState({ width: 1200, height: 800 });
  const measureRef = useRef(null);
  const previewRef = useRef(null);
  const toastTimer = useRef(0);

  const words = book?.words;
  const info = useMemo(() => getSheetBookInfo(words || []), [words]);
  const rangeWords = useMemo(() => getSheetRangeWords(words || [], cond), [words, cond]);
  const filtered = useMemo(() => getSheetPool(words || [], cond), [words, cond]);
  const pool = useMemo(() => filtered.filter(canMakeSheetBlank), [filtered]);
  const pagePlan = useMemo(() => getSheetPagePlan(split, counts, plan), [split, counts, plan]);
  const total = pagePlan.reduce((sum, page) => sum + page.length, 0);
  const condKey = JSON.stringify([{ ...cond, days: [...cond.days].sort((a, b) => a - b), stars: [...cond.stars].sort(), schools: [...cond.schools].sort() }, pickMode, pagePlan, pickMode === "pick" ? [...chosen].sort((a, b) => a - b) : null]);
  const isList = pickMode === "pick" && (showList || !exam);

  const notify = (text) => {
    window.clearTimeout(toastTimer.current);
    setToast(text);
    toastTimer.current = window.setTimeout(() => setToast(""), 4500);
  };
  useEffect(() => () => window.clearTimeout(toastTimer.current), []);

  useEffect(() => {
    saveSheetValue("work", book ? { cond, pickMode, split, counts, plan, extraOpen, chosen, exam, showList } : null);
  }, [book, cond, pickMode, split, counts, plan, extraOpen, chosen, exam, showList]);
  useEffect(() => {
    saveSheetValue("settings", settings);
  }, [settings]);

  const clearWork = (nextInfo) => {
    setCond({ ...SHEET_DEFAULT_COND, to: nextInfo.maxPos });
    setPickMode("random");
    setSplit("auto");
    setCounts(SHEET_EMPTY_COUNTS);
    setPlan([SHEET_EMPTY_COUNTS]);
    setExtraOpen(false);
    setChosen([]);
    setExam(null);
    setShowList(false);
    setPicked(0);
    setTestPage(0);
    setAnswerPage(0);
  };

  const handleFile = async (file) => {
    if (!file || busy) return;
    setBusy(true);
    setError("");
    try {
      const next = await readSheetFile(file);
      clearWork(getSheetBookInfo(next.words));
      setBook(next);
      saveSheetValue("book", packSheetBook(next));
      const failed = next.words.filter((word) => !canMakeSheetBlank(word)).length;
      if (failed) notify(`빈칸을 만들 수 없는 단어 ${failed}개는 문제에 나오지 않습니다`);
    } catch (readError) {
      const text = /칸|줄|단어/.test(readError.message || "") ? readError.message : "엑셀 파일을 읽지 못했습니다. xlsx 파일인지 확인해 주세요.";
      if (book) notify(text);
      else setError(text);
    } finally {
      setBusy(false);
    }
  };

  const handleMake = () => {
    const chosenWords = pickMode === "pick" ? chosen.map((index) => words[index]) : null;
    if (!chosenWords && !cond.days.length) return notify("DAY를 먼저 골라 주세요");
    if (!total) return notify("문제 수를 먼저 적어 주세요");
    if (chosenWords && !chosen.length) return notify("단어를 먼저 골라 주세요");
    if (chosenWords && chosen.length !== total) return notify(chosen.length > total ? `고른 단어가 문제 수보다 ${chosen.length - total}개 많습니다. 문제 수를 맞춰 주세요` : `고른 단어가 문제 수보다 ${total - chosen.length}개 모자랍니다. 단어를 더 고르거나 문제 수를 줄여 주세요`);
    if (!chosenWords && cond.from > cond.to) return notify("번호 범위를 확인해 주세요. 시작 번호가 끝 번호보다 큽니다");
    if (!chosenWords && !pool.length) return notify("조건에 맞는 단어가 없습니다. 조건을 줄여 주세요");
    const snapshot = { ...cond };
    if (chosenWords) snapshot.days = [...new Set([...chosenWords.map((word) => word.day)])];
    const made = makeSheetExam({ words, cond: snapshot, pagePlan, chosen: chosenWords });
    setExam({ ...made, key: condKey, dayLabel: formatSheetDays(chosenWords ? snapshot.days : cond.days), pick: chosenWords ? cond : null });
    setShowList(false);
    setPicked(0);
    setTestPage(0);
    setAnswerPage(0);
    setToast("");
    if (made.made < made.asked) notify(`${made.asked}문제 중 ${made.made}문제만 만들었습니다. 조건에 맞는 단어가 모자랍니다`);
    return undefined;
  };

  const handleRedraw = () => {
    const again = makeSheetExam({
      words,
      cond: exam.cond,
      pagePlan: exam.pages.map((page) => page.items.map((item) => item.type)),
      chosen: exam.pick ? exam.pages.flatMap((page) => page.items.map((item) => words[item.w])) : null,
    });
    setExam({ ...exam, pages: again.pages, id: again.id });
    setPicked(0);
  };

  const handleChange = (kind) => {
    const pageIndex = exam.pages.findIndex((_, index) => picked <= exam.pages.slice(0, index + 1).reduce((sum, page) => sum + page.items.length, 0));
    const before = exam.pages.slice(0, pageIndex).reduce((sum, page) => sum + page.items.length, 0);
    const source = exam.pick ? { ...exam, cond: { ...exam.cond, ...exam.pick, days: exam.cond.days } } : exam;
    const next = changeSheetQuestion({ words, exam: source, pageIndex, itemIndex: picked - before - 1, kind });
    if (!next) return notify("조건에 맞는 다른 단어가 없습니다");
    setExam({ ...next, cond: exam.cond });
    return undefined;
  };

  const handleReset = () => {
    setConfirmOpen(false);
    clearWork(info);
    notify("처음부터 시작합니다");
  };

  // 시험지와 정답지에 들어갈 줄
  const testPages = useMemo(() => {
    let no = 0;
    return (exam?.pages || []).map((page, index) => ({
      no: index + 1,
      bank: page.bank,
      rows: page.items.map((item) => {
        no += 1;
        return { no, item, page: index + 1, bank: page.bank };
      }),
    }));
  }, [exam]);
  const answerPages = useMemo(() => splitSheetAnswers(testPages.flatMap((page) => page.rows), testPages, settings.answerPages), [testPages, settings.answerPages]);
  const made = testPages.reduce((sum, page) => sum + page.rows.length, 0);
  const dayText = exam && settings.showDay ? exam.dayLabel : "";
  const dateText = settings.showDate && getTodayKoreanString();
  const countText = settings.showCount && `${made}문항`;

  // A4에 맞추기: 문제나 설정이 바뀔 때마다 다시 잰다.
  const measure = () => {
    const root = measureRef.current;
    if (!root) return;
    const test = measureSheetPages([...root.querySelectorAll('[data-sheet-page="test"]')], { wanted: settings.fit ? settings.testFitSize ?? 17 : settings.testSize, max: settings.fit ? 17 : 20, fill: settings.fit });
    const answer = measureSheetPages([...root.querySelectorAll('[data-sheet-page="answer"]')], { wanted: settings.fit ? settings.answerFitSize ?? 15.5 : settings.answerSize, max: settings.fit ? 15.5 : 20, fill: settings.fit });
    if (test && answer) setLayout((prev) => (JSON.stringify(prev) === JSON.stringify({ test, answer }) ? prev : { test, answer }));
  };
  useLayoutEffect(measure, [exam, settings, isList]); // eslint-disable-line
  useEffect(() => {
    let alive = true;
    document.fonts?.ready.then(() => alive && measure());
    return () => {
      alive = false;
    };
  }, [exam?.id]); // eslint-disable-line

  useEffect(() => {
    const node = previewRef.current;
    if (!node) return undefined;
    const update = () => node.clientWidth && setBox((prev) => (prev.width === node.clientWidth && prev.height === node.clientHeight ? prev : { width: node.clientWidth, height: node.clientHeight }));
    update();
    const observer = new ResizeObserver(update);
    observer.observe(node);
    return () => observer.disconnect();
  }, [Boolean(exam), isList, Boolean(book)]); // eslint-disable-line

  // 인쇄: 화면에 보이는 쪽과 같은 것을 A4 크기로 내보낸다.
  useEffect(() => {
    if (!printKind) return undefined;
    const oldTitle = document.title;
    const finish = () => setPrintKind("");
    window.addEventListener("afterprint", finish);
    let alive = true;
    Promise.resolve(document.fonts?.ready).then(() => window.setTimeout(() => {
      if (!alive) return;
      document.title = `${printKind === "answer" ? settings.answerTitle : settings.title}_${exam.dayLabel}_${made}문제`.replace(/[\\/:*?"<>|]/g, "");
      window.print();
    }, 80));
    return () => {
      alive = false;
      document.title = oldTitle;
      window.removeEventListener("afterprint", finish);
    };
  }, [printKind]); // eslint-disable-line

  const safeTest = Math.min(testPage, Math.max(0, testPages.length - 1));
  const safeAnswer = Math.min(answerPage, Math.max(0, answerPages.length - 1));
  const movePage = (kind, next) => {
    if (kind !== "answer") {
      setPicked(0);
      setTestPage(Math.min(next, testPages.length - 1));
    }
    if (kind !== "test") setAnswerPage(Math.min(next, answerPages.length - 1));
  };
  const scale = Math.max(0.4, Math.min((box.width - 70) / 2 / SHEET_WIDTH, (box.height - 51) / SHEET_HEIGHT));
  const pickedItem = testPages[safeTest]?.rows.find((row) => row.no === picked)?.item;
  const canChangeExample = pickedItem && getSheetBlanks(words[pickedItem.w]).filter(Boolean).length > 1;
  const toolClass = { background: "#2563eb", color: "#ffffff", borderRadius: "8px", padding: "7px 13px", fontSize: "15px", fontWeight: 900, boxShadow: "0 2px 8px rgba(0,0,0,.28)", whiteSpace: "nowrap" };
  const tools = (
    <div style={{ position: "absolute", right: "10px", top: "-25px", display: "flex", gap: "5px", zIndex: 5 }} onClick={(event) => event.stopPropagation()}>
      <button type="button" style={toolClass} onClick={() => handleChange("word")}>↻ 다른 단어로</button>
      {canChangeExample && <button type="button" style={toolClass} onClick={() => handleChange("example")}>다른 예문으로</button>}
    </div>
  );
  const renderTest = (page, extra) => <SheetTestPage key={page.no} page={page} pageCount={testPages.length} dayText={dayText} metaText={[dateText, countText].filter(Boolean)} words={words} settings={settings} fit={layout.test?.pages[page.no - 1]} {...extra} />;
  const renderAnswer = (rows, index) => <SheetAnswerPage key={index} rows={rows} pageNo={index + 1} pageCount={answerPages.length} metaText={[dateText, dayText, countText].filter(Boolean)} words={words} settings={settings} fit={layout.answer?.pages[index]} />;
  const barButton = "rounded-[9px] border px-[15px] py-[7px] text-[13px] font-bold whitespace-nowrap";
  const headButton = "rounded-lg border border-white/50 px-[14px] py-[5px] text-[12.5px] font-bold text-white hover:bg-white/15";
  const isStale = exam && exam.key !== condKey;

  return (
    <div className="flex h-screen min-h-[640px] min-w-[1180px] flex-col bg-[#eef2f7] text-slate-900" style={{ letterSpacing: "-0.02em" }}>
      <header className="flex h-[46px] shrink-0 items-center gap-2 bg-gradient-to-r from-blue-900 via-blue-600 to-sky-500 px-[18px] text-white">
        <h1 className="text-[17px] font-black">예문 테스트지 생성 프로그램</h1>
        <span className="rounded-[5px] bg-white/20 px-[7px] py-[1px] text-[11px] font-bold">v2.2</span>
        <span className="flex-1" />
        {book && <button type="button" onClick={() => setConfirmOpen(true)} className={headButton}>새로 시작</button>}
        <button type="button" onClick={onSwitchMode} className={headButton}>이전 방식</button>
      </header>

      {!book ? <SheetUpload busy={busy} error={error} onFile={handleFile} /> : (
        <div className="flex min-h-0 flex-1">
          <SheetLeft book={book} info={info} cond={cond} setCond={setCond} pool={pool} rangeWords={rangeWords} pickMode={pickMode} setPickMode={(mode) => {
            setPickMode(mode);
            setShowList(mode === "pick");
          }} split={split} setSplit={setSplit} counts={counts} setCounts={setCounts} plan={plan} setPlan={setPlan} extraOpen={extraOpen} setExtraOpen={setExtraOpen} chosenCount={chosen.length} total={total} pageCount={pagePlan.length} onMake={handleMake} onFile={handleFile} notify={notify} />

          {isList ? <SheetWordList words={words} pool={filtered} chosen={chosen} setChosen={setChosen} hasExam={book.hasExam} hasStar={book.hasStar} onBack={exam ? () => setShowList(false) : null} /> : (
            <main className="flex min-w-0 flex-1 flex-col px-[14px] py-[10px]">
              <div className="mb-[9px] flex h-[35px] items-center gap-2">
                {exam ? (
                  <>
                    <p className="truncate text-[16px] font-black" title={exam.dayLabel}>{exam.dayLabel} · {made}문제 · A4 {testPages.length}쪽</p>
                    <button type="button" onClick={handleRedraw} className={cx(barButton, "border-slate-300 bg-white hover:bg-slate-50")}>↻ 다시 뽑기</button>
                    {pickMode === "pick" && <button type="button" onClick={() => setShowList(true)} className={cx(barButton, "border-blue-600 bg-white text-blue-700 hover:bg-blue-50")}>단어 목록</button>}
                    <span className="flex-1" />
                    {settings.fit && <span className="whitespace-nowrap rounded-full bg-emerald-100 px-3 py-[5px] text-[12.5px] font-bold text-emerald-700">A4 꽉 채움 적용 중</span>}
                    <button type="button" aria-pressed={settings.fit} onClick={() => setSettings((prev) => ({ ...prev, fit: !prev.fit, testFitSize: null, answerFitSize: null }))} className={cx(barButton, "border-emerald-600 bg-emerald-600 text-white hover:bg-emerald-700")}>A4 꽉 채우기</button>
                    <button type="button" onClick={() => setPrintKind("test")} className={cx(barButton, "border-blue-600 bg-blue-600 text-white hover:bg-blue-700")}>시험지 인쇄 / PDF</button>
                    <button type="button" onClick={() => setPrintKind("answer")} className={cx(barButton, "border-violet-600 bg-violet-600 text-white hover:bg-violet-700")}>정답지 인쇄 / PDF</button>
                  </>
                ) : <p className="text-[16px] font-black">시험지 · 정답지 미리보기</p>}
              </div>
              {(isStale || (exam && exam.made < exam.asked)) && (
                <p className="mb-[9px] shrink-0 rounded-lg border border-amber-300 bg-amber-50 px-3 py-[6px] text-[13px] font-bold text-amber-800">
                  {isStale ? "조건이 바뀌었습니다. 왼쪽 아래 버튼을 누르면 바뀐 조건으로 만듭니다" : `${exam.asked}문제 중 ${exam.made}문제만 만들었습니다. 조건에 맞는 단어가 모자랍니다`}
                </p>
              )}
              <div ref={previewRef} className="min-h-0 flex-1 overflow-auto rounded-xl bg-[#d9e1ec]">
                {exam ? (
                  <div className="relative flex min-w-fit justify-center gap-[26px] px-4 py-[8px]">
                    <SheetPagerBoth page={testPages.length >= answerPages.length ? safeTest : safeAnswer} count={Math.max(testPages.length, answerPages.length)} onMove={(next) => movePage("both", next)} />
                    {[["시험지", "test", safeTest, testPages.length], ["정답지", "answer", safeAnswer, answerPages.length]].map(([label, kind, page, count]) => (
                      <div key={kind} style={{ width: SHEET_WIDTH * scale }}>
                        <SheetPager label={label} page={page} count={count} onMove={(next) => movePage(kind, next)} />
                        <div data-preview={kind} className="bg-white shadow-lg" style={{ width: SHEET_WIDTH * scale, height: SHEET_HEIGHT * scale }}>
                          <div style={{ width: SHEET_WIDTH, height: SHEET_HEIGHT, transform: `scale(${scale})`, transformOrigin: "0 0" }}>
                            {kind === "test"
                              ? testPages[page] && renderTest(testPages[page], { picked, tools, onPick: (row) => setPicked((prev) => (prev === row.no ? 0 : row.no)) })
                              : answerPages[page] && renderAnswer(answerPages[page], page)}
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                ) : <p className="flex h-full items-center justify-center text-[18px] font-black text-slate-500">DAY와 문제 수를 정하고 [만들기]를 눌러 주세요</p>}
              </div>
            </main>
          )}
          {!isList && <SheetRight settings={settings} setSettings={setSettings} layout={layout} total={made} answerPageCount={answerPages.length} />}
        </div>
      )}

      {exam && words && !isList && (
        <div ref={measureRef} aria-hidden="true" data-sheet-measure="" style={{ position: "fixed", left: -10000, top: 0, width: SHEET_WIDTH, height: 10, overflow: "hidden", visibility: "hidden", pointerEvents: "none" }}>
          {testPages.map((page) => renderTest(page))}
          {answerPages.map(renderAnswer)}
        </div>
      )}
      {toast && <div role="status" className="pointer-events-none fixed bottom-6 left-1/2 z-50 -translate-x-1/2 whitespace-nowrap rounded-full bg-slate-900 px-6 py-3 text-[14px] font-black text-white shadow-xl">{toast}</div>}
      {confirmOpen && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40">
          <div role="dialog" aria-label="새로 시작" className="w-[420px] rounded-2xl bg-white p-6 text-center shadow-2xl">
            <p className="text-[20px] font-black">새로 시작할까요?</p>
            <p className="mt-2 text-[14px] font-bold text-slate-600">조건과 시험지만 비웁니다. 올린 엑셀은 그대로 남습니다.</p>
            <div className="mt-5 grid grid-cols-2 gap-2">
              <button type="button" onClick={() => setConfirmOpen(false)} className={sheetButton(false, "!py-[10px] !text-[15px]")}>취소</button>
              <button type="button" onClick={handleReset} className={sheetButton(true, "!py-[10px] !text-[15px]")}>비우고 시작</button>
            </div>
          </div>
        </div>
      )}
      {busy && book && <div className="fixed inset-0 z-50 flex items-center justify-center bg-white/70 text-[24px] font-black"><Loader2 className="mr-3 h-8 w-8 animate-spin text-blue-600" />엑셀을 읽는 중입니다</div>}
      {printKind && createPortal(
        <div className="sheet-print-root">
          <style>{`
            @page { size: A4; margin: 0; }
            @media screen { .sheet-print-root { position: fixed; left: -10000px; top: 0; width: 794px; height: 10px; overflow: hidden; } }
            @media print {
              html, body { display: block !important; margin: 0 !important; padding: 0 !important; width: 210mm !important; height: auto !important; min-height: 0 !important; overflow: visible !important; background: #ffffff !important; }
              body > *:not(.sheet-print-root) { display: none !important; }
              .sheet-print-root, .sheet-print-root * { -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; }
              .sheet-print-page { width: 210mm; height: 296.9mm; overflow: hidden; break-after: page; break-inside: avoid; }
              .sheet-print-page:last-child { break-after: auto; }
            }
          `}</style>
          {(printKind === "answer" ? answerPages.map(renderAnswer) : testPages.map((page) => renderTest(page))).map((page) => <div key={page.key} className="sheet-print-page">{page}</div>)}
        </div>,
        document.body
      )}
    </div>
  );
}

// 새 방식이 먼저 나오고, [이전 방식]을 누르면 원래 프로그램이 그대로 나온다. 두 화면 모두 남겨 두어 하던 작업이 지워지지 않는다.
export default function ExamContextExtractorPanel() {
  const [mode, setMode] = useState("new");
  const [classicOpened, setClassicOpened] = useState(false);

  return (
    <>
      <div style={{ display: mode === "new" ? "block" : "none" }}>
        <ExampleTestPanel onSwitchMode={() => {
          setClassicOpened(true);
          setMode("classic");
        }} />
      </div>
      {classicOpened && (
        <div style={{ display: mode === "classic" ? "block" : "none" }}>
          <ClassicContextPanel onSwitchMode={() => setMode("new")} />
        </div>
      )}
    </>
  );
}

// 이전 방식: 엑셀 + PDF에서 문맥을 찾는 원래 프로그램
function ClassicContextPanel({ onSwitchMode }) {
  const [activeStep, setActiveStep] = useState("upload");
  const [sourceMode, setSourceMode] = useState("exam");

  const [vocabFile, setVocabFile] = useState(null);
  const [vocabWorkbookInfo, setVocabWorkbookInfo] = useState(null);
  const [problemPdfFile, setProblemPdfFile] = useState(null);
  const [answerPdfFile, setAnswerPdfFile] = useState(null);

  const [words, setWords] = useState([]);
  const [pages, setPages] = useState([]);
  const [candidates, setCandidates] = useState([]);
  const [selectedCandidateId, setSelectedCandidateId] = useState("");

  const [selectedDayNos, setSelectedDayNos] = useState([1]);
  const [rangeMode, setRangeMode] = useState("1-10");
  const [difficulty, setDifficulty] = useState("normal");
  const [minConfidence, setMinConfidence] = useState("중");
  const [extractionMode, setExtractionMode] = useState(DEFAULT_EXTRACTION_MODE);

  const [exportSettings, setExportSettings] = useState(DEFAULT_EXPORT_SETTINGS);

  const [loading, setLoading] = useState(false);
  const [pdfExporting, setPdfExporting] = useState("");
  const [progressMessage, setProgressMessage] = useState("");
  const [errorMessage, setErrorMessage] = useState("");
  const [editingCandidate, setEditingCandidate] = useState(null);
  const [pdfPreviewScale, setPdfPreviewScale] = useState(1.2);
  const [pdfPreviewUrl, setPdfPreviewUrl] = useState("");
  const [pdfPreviewLoading, setPdfPreviewLoading] = useState(false);
  const [pdfPreviewError, setPdfPreviewError] = useState("");
  const [pdfPreviewObjectUrl, setPdfPreviewObjectUrl] = useState("");
  const [bulkSourceExamName, setBulkSourceExamName] = useState("");

  const dayOptions = useMemo(() => splitIntoDayOptions(words), [words]);

  const selectedDayInfos = useMemo(() => {
    return dayOptions.filter((item) => selectedDayNos.includes(item.dayNo));
  }, [dayOptions, selectedDayNos]);

  const selectedDayLabel = useMemo(() => {
    if (!selectedDayInfos.length) return "DAY 선택 없음";
    return selectedDayInfos.map((item) => `DAY ${item.dayNo}`).join(", ");
  }, [selectedDayInfos]);

  const selectedDayWords = useMemo(() => {
    return words.filter((word) => selectedDayNos.includes(word.dayNo));
  }, [words, selectedDayNos]);

  const selectedRangeWords = useMemo(() => {
    if (!selectedDayWords.length) return [];

    if (rangeMode === "all") return selectedDayWords;

    const [startText, endText] = rangeMode.split("-");
    const localStart = Number(startText) || 1;
    const localEnd = Number(endText) || DAY_SIZE;

    return selectedDayWords.filter((word) => {
      const localNo = ((Number(word.no) - 1) % DAY_SIZE) + 1;
      return localNo >= localStart && localNo <= localEnd;
    });
  }, [rangeMode, selectedDayWords]);

  const visibleCandidates = useMemo(() => {
    return candidates.filter((item) => selectedDayNos.includes(item.dayNo));
  }, [candidates, selectedDayNos]);

  const normalizedVisibleCandidates = useMemo(() => {
    return visibleCandidates.map((item) => normalizeCandidateQuestion(item, selectedDayWords, words, difficulty));
  }, [difficulty, selectedDayWords, visibleCandidates, words]);

  const selectedCandidate = useMemo(() => {
    const found = normalizedVisibleCandidates.find((item) => item.id === selectedCandidateId) || normalizedVisibleCandidates[0] || null;
    return found;
  }, [normalizedVisibleCandidates, selectedCandidateId]);

  const allPrintableCandidates = useMemo(() => {
    return getPrintableCandidates(candidates, selectedDayWords, words, difficulty);
  }, [candidates, difficulty, selectedDayWords, words]);

  const printableCandidates = useMemo(() => {
    return getLimitedPrintableCandidates(allPrintableCandidates, exportSettings);
  }, [allPrintableCandidates, exportSettings]);

  const sourcePdfFile = problemPdfFile;

  useEffect(() => {
    if (!sourcePdfFile) {
      setPdfPreviewObjectUrl("");
      return undefined;
    }

    const objectUrl = URL.createObjectURL(sourcePdfFile);
    setPdfPreviewObjectUrl(objectUrl);

    return () => {
      URL.revokeObjectURL(objectUrl);
    };
  }, [sourcePdfFile]);

  useEffect(() => {
    let cancelled = false;

    const run = async () => {
      if (!sourcePdfFile || !selectedCandidate?.pageNo) {
        setPdfPreviewUrl("");
        setPdfPreviewError("");
        return;
      }

      setPdfPreviewLoading(true);
      setPdfPreviewError("");

      try {
        const dataUrl = await renderPdfPageToDataUrl(sourcePdfFile, selectedCandidate.pageNo, pdfPreviewScale);
        if (!cancelled) setPdfPreviewUrl(dataUrl);
      } catch (error) {
        if (!cancelled) {
          setPdfPreviewUrl("");
          setPdfPreviewError(error.message || "PDF 페이지 이미지를 렌더링하지 못했습니다.");
        }
      } finally {
        if (!cancelled) setPdfPreviewLoading(false);
      }
    };

    run();

    return () => {
      cancelled = true;
    };
  }, [sourcePdfFile, selectedCandidate?.pageNo, pdfPreviewScale]);

  const selectedCount = candidates.filter((item) => item.selected && !item.excluded).length;
  const excludedCount = candidates.filter((item) => item.excluded || !item.selected).length;
  // 딜레이 수정: 후보·DAY·단어장·난이도가 바뀔 때만 다시 계산 (탭·버튼·출력 설정·글자 입력 때는 저장된 값 사용)
  const notReadyCount = useMemo(() => {
    return candidates
      .map((item) => normalizeCandidateQuestion(item, selectedDayWords, words, difficulty))
      .filter((item) => item.selected && !item.excluded && !item.problemReady).length;
  }, [candidates, selectedDayWords, words, difficulty]);

  const currentSourceMeta = SOURCE_MODES.find((item) => item.id === sourceMode) || SOURCE_MODES[0];

  const updateCandidate = (id, patch) => {
    setCandidates((prev) => prev.map((item) => (item.id === id ? { ...item, ...patch } : item)));
  };

  const updateVisibleCandidateSelection = (checked) => {
    const visibleIds = new Set(normalizedVisibleCandidates.map((item) => item.id));

    setCandidates((prev) =>
      prev.map((item) =>
        visibleIds.has(item.id)
          ? { ...item, selected: checked, excluded: false }
          : item
      )
    );
  };

  const updateCandidateSourceExamName = (id, value) => {
    updateCandidate(id, { sourceExamName: value });
  };

  const applyBulkSourceExamName = () => {
    const value = String(bulkSourceExamName || "").trim();
    if (!value) return;

    setCandidates((prev) =>
      prev.map((item) =>
        item.selected && !item.excluded
          ? { ...item, sourceExamName: value }
          : item
      )
    );
  };

  const updateExportSetting = (key, value) => {
    setExportSettings((prev) => {
      if (key === "questionCountMode" && !["all", "custom"].includes(value)) {
        return { ...prev, questionCountMode: value, questionCount: Number(value) || prev.questionCount };
      }
      return { ...prev, [key]: value };
    });
  };

  const moveStep = (direction) => {
    const currentIndex = STEPS.findIndex((item) => item.id === activeStep);
    const nextIndex = clamp(currentIndex + direction, 0, STEPS.length - 1);
    setActiveStep(STEPS[nextIndex].id);
  };

    const handleVocabularyUpload = async (file) => {
    if (!file) return;

    setErrorMessage("");
    setVocabFile(file);

    try {
      const result = await readExcelVocabulary(file);
      const storedExcelCandidates = createStoredExcelCandidatesFromWords({
        words: result.words,
        dayWords: result.words,
        allWords: result.words,
        difficulty,
      });

      setWords(result.words);
      setVocabWorkbookInfo({
        workbook: result.workbook,
        sheetName: result.sheetName,
      });
      setCandidates(storedExcelCandidates);
      setSelectedCandidateId(storedExcelCandidates[0]?.id || "");
      setSelectedDayNos([1]);
      setActiveStep("upload");

      if (storedExcelCandidates.length) {
        setProgressMessage(`엑셀 문제은행에서 저장된 문제 ${storedExcelCandidates.length}개를 불러왔습니다.`);
        setTimeout(() => setProgressMessage(""), 2500);
      }
    } catch (error) {
      setErrorMessage(error.message || "단어장 업로드 중 오류가 발생했습니다.");
    }
  };

    const handleSourcePdfUpload = (file) => {
    setProblemPdfFile(file);
    setPages([]);
    setCandidates((prev) => prev.filter((item) => item.sourceMode === "excel-bank"));
    setSelectedCandidateId((prev) => prev || "");
    setPdfPreviewUrl("");
    setPdfPreviewError("");
  };

    const handleExtract = async () => {
    if (!vocabFile || !words.length) {
      setErrorMessage("엑셀 단어장을 먼저 업로드해주세요.");
      setActiveStep("upload");
      return;
    }

    if (!selectedRangeWords.length) {
      setErrorMessage("선택한 DAY/범위에 해당하는 단어가 없습니다.");
      setActiveStep("day");
      return;
    }

    const storedCandidatesInRange = candidates.filter((item) => {
      if (item.sourceMode !== "excel-bank") return false;
      if (!selectedDayNos.includes(item.dayNo)) return false;

      return selectedRangeWords.some((word) => {
        return (
          Number(word.no) === Number(item.no) &&
          normalizeEnglishWord(word.en) === normalizeEnglishWord(item.word || item.answerWord)
        );
      });
    });

    const targetWordsForPdf = filterWordsWithoutStoredProblems(selectedRangeWords, candidates);

    if (!targetWordsForPdf.length) {
      setSelectedCandidateId(storedCandidatesInRange[0]?.id || "");
      setActiveStep("review");
      setProgressMessage(`엑셀 문제은행 저장값 ${storedCandidatesInRange.length}개를 우선 사용합니다. PDF/OCR 재추출 대상 단어가 없습니다.`);
      setTimeout(() => setProgressMessage(""), 3000);
      return;
    }

    if (!sourcePdfFile) {
      setErrorMessage(sourceMode === "mvp" ? "MVP 단어장 PDF를 업로드해주세요." : "기출문제 PDF를 업로드해주세요.");
      setActiveStep("upload");
      return;
    }

    setLoading(true);
    setErrorMessage("");
    setProgressMessage("PDF 페이지와 OCR 보조 텍스트를 준비하는 중입니다...");

    try {
      let extractedPages = pages;

      if (!extractedPages.length) {
        extractedPages = await extractTextPagesFromPdf(
          sourcePdfFile,
          ({ pageNo, total, phase }) => {
            const phaseLabel =
              phase === "text"
                ? "OCR 텍스트 레이어 보조 확인 중"
                : phase === "done"
                  ? "페이지 정보 확인 완료"
                  : "PDF 페이지 확인 중";

            setProgressMessage(`${currentSourceMeta.title} ${phaseLabel}... ${pageNo}/${total}페이지`);
          },
          {
            targetWords: targetWordsForPdf,
          }
        );

        setPages(extractedPages);
      }

      let visionCandidates = [];
      let textCandidates = [];

      if (extractionMode !== "ocr-only") {
        const visionPages = findPagesForVision({
          pages: extractedPages,
          targetWords: targetWordsForPdf,
          sourceMode,
          maxPages: VISION_FALLBACK_MAX_PAGES,
        });

        setProgressMessage(`Vision API로 단어장 구조를 분석하는 중입니다... ${visionPages.length}페이지 / ${targetWordsForPdf.length}개 단어`);

        visionCandidates = await extractCandidatesWithVisionApi({
          sourcePdfFile,
          sourceMode,
          pages: visionPages,
          words: targetWordsForPdf,
          dayWords: selectedDayWords,
          allWords: words,
          pdfFileName: sourcePdfFile.name,
          difficulty,
          minConfidence,
          onProgress: ({ pageNo, total, phase, index }) => {
            const phaseLabel =
              phase === "render"
                ? "페이지 이미지 렌더링 중"
                : phase === "vision"
                  ? "서버 Vision API 분석 중"
                  : phase === "done"
                    ? "Vision 분석 완료"
                    : "Vision 분석 준비 중";

            setProgressMessage(`${currentSourceMeta.title} ${phaseLabel}... ${index || pageNo}/${total}페이지`);
          },
        });

        setProgressMessage("MVP 영어 예문만 정제하는 중입니다...");
        visionCandidates = visionCandidates
          .map((candidate) => normalizeCandidateQuestion(candidate, selectedDayWords, words, difficulty))
          .filter(Boolean);
      }

      const missingAfterVision = getMissingWords(targetWordsForPdf, visionCandidates);
      const shouldUseOcrAssist =
        extractionMode === "ocr-only" ||
        (extractionMode === "vision-first-ocr-assist" && (!visionCandidates.length || missingAfterVision.length));

      if (shouldUseOcrAssist) {
        const ocrTargetWords =
          extractionMode === "ocr-only"
            ? targetWordsForPdf
            : missingAfterVision.length
              ? missingAfterVision
              : targetWordsForPdf;

        const ocrPages =
          extractionMode === "ocr-only"
            ? extractedPages
            : findPagesForOcrAssist({
                pages: extractedPages,
                missingWords: ocrTargetWords,
                sourceMode,
              });

        const pagesForExtract =
          sourceMode === "mvp"
            ? buildMvpExampleOnlyPages({ pages: ocrPages, words: ocrTargetWords })
            : ocrPages;

        setProgressMessage(
          extractionMode === "ocr-only"
            ? "OCR 텍스트 기반 후보를 찾는 중입니다..."
            : `Vision 누락 단어를 OCR 보조 후보로 확인하는 중입니다... ${ocrTargetWords.length}개 단어`
        );

        textCandidates = extractCandidatesFromPages({
          words: ocrTargetWords,
          dayWords: selectedDayWords,
          allWords: words,
          pages: pagesForExtract,
          pdfFileName: sourcePdfFile.name,
          difficulty,
          minConfidence,
          maxCandidatesPerWord: sourceMode === "mvp" ? 2 : 3,
          sourceMode,
        });

        textCandidates = textCandidates
          .map((candidate) => normalizeCandidateQuestion(candidate, selectedDayWords, words, difficulty))
          .filter(Boolean);
      }

      setProgressMessage("Vision 후보와 OCR 보조 후보를 병합하는 중입니다...");

      const extractedCandidates =
        extractionMode === "vision-only"
          ? mergeAndDedupeCandidates([], visionCandidates)
          : extractionMode === "ocr-only"
            ? mergeAndDedupeCandidates(textCandidates, [])
            : mergeAndDedupeCandidates(visionCandidates, textCandidates);

      if (!extractedCandidates.length) {
        throw new Error(
          extractionMode === "vision-only"
            ? "Vision API 분석 결과에서 엑셀에 저장되지 않은 단어의 문제 후보를 찾지 못했습니다. 서버 API 응답과 선택 범위를 확인해주세요."
            : extractionMode === "ocr-only"
              ? "OCR 텍스트 레이어에서 엑셀에 저장되지 않은 단어의 예문 후보를 찾지 못했습니다. OCR 품질과 단어 범위를 확인해주세요."
              : "Vision API 우선 분석과 OCR 보조 분석을 모두 진행했지만 엑셀에 저장되지 않은 단어의 문제 후보를 찾지 못했습니다. 서버 API 응답, OCR 품질, 단어 범위를 확인해주세요."
        );
      }

      setCandidates((prev) => {
        const keepOthers = prev.filter((item) => {
          if (item.sourceMode === "excel-bank") return true;

          const sameDay = selectedDayNos.includes(item.dayNo);
          const sameRange = targetWordsForPdf.some((word) => {
            return (
              Number(word.no) === Number(item.no) &&
              normalizeEnglishWord(word.en) === normalizeEnglishWord(item.word || item.answerWord)
            );
          });
          const sameSource = item.sourceMode === sourceMode;

          return !(sameDay && sameRange && sameSource);
        });

        return [...keepOthers, ...extractedCandidates].sort((a, b) => a.no - b.no || a.pageNo - b.pageNo);
      });

      setSelectedCandidateId(storedCandidatesInRange[0]?.id || extractedCandidates[0]?.id || "");
      setActiveStep("review");
      setProgressMessage(
        `추출 완료: 엑셀 저장값 ${storedCandidatesInRange.length}개 우선 사용 · 신규 추출 ${extractedCandidates.length}개 · Vision ${visionCandidates.length}개 · OCR 보조 ${textCandidates.length}개`
      );
    } catch (error) {
      setErrorMessage(error.message || "문맥 추출 중 오류가 발생했습니다.");
    } finally {
      setLoading(false);
      setTimeout(() => setProgressMessage(""), 3500);
    }
  };

  const handleSaveExcel = () => {
    try {
      saveCandidatesToExcel({
        candidates,
        vocabWorkbook: vocabWorkbookInfo?.workbook,
        vocabSheetName: vocabWorkbookInfo?.sheetName,
        vocabFile,
        words,
        dayWords: selectedDayWords,
        allWords: words,
        difficulty,
      });
    } catch (error) {
      setErrorMessage(error.message || "엑셀 저장 중 오류가 발생했습니다.");
    }
  };

  const handleExportPdf = async (type) => {
    setPdfExporting(type);
    setErrorMessage("");
    setProgressMessage(type === "answer" ? "정답지 인쇄 화면을 준비하는 중입니다..." : "문제지 인쇄 화면을 준비하는 중입니다...");

    try {
      await exportCandidatesPdf({
        candidates: printableCandidates,
        type,
        settings: exportSettings,
        meta: {
          dayLabel: selectedDayLabel,
          count: printableCandidates.length,
          sourceLabel: exportSettings.testSourceLabel || "",
        },
      });

      setProgressMessage(type === "answer" ? "정답지 인쇄 화면 준비 완료" : "문제지 인쇄 화면 준비 완료");
    } catch (error) {
      setErrorMessage(error.message || "PDF 생성 중 오류가 발생했습니다.");
    } finally {
      setPdfExporting("");
      setTimeout(() => setProgressMessage(""), 2200);
    }
  };

  const handleDownloadTxt = () => {
    try {
      downloadCandidatesAsTxt(candidates, selectedDayWords, words, difficulty);
    } catch (error) {
      setErrorMessage(error.message || "TXT 저장 중 오류가 발생했습니다.");
    }
  };

  const applyEditingCandidate = () => {
    if (!editingCandidate?.id) return;

    const normalized = normalizeCandidateQuestion(editingCandidate, selectedDayWords, words, difficulty);

    updateCandidate(editingCandidate.id, {
      contextText: normalized.contextText,
      translation: editingCandidate.translation || "",
      blankContext: normalized.blankContext,
      blankQuestion: normalized.blankQuestion,
      options: normalized.options,
      answerIndex: normalized.answerIndex,
      memo: editingCandidate.memo,
      problemReady: normalized.problemReady,
    });

    setEditingCandidate(null);
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <header className="sticky top-0 z-20 border-b border-slate-200 bg-white/90 backdrop-blur">
        <div className="flex h-16 items-center justify-between px-6">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-blue-600 text-white">
              <Search className="h-5 w-5" />
            </div>
            <div>
              <h1 className="text-xl font-black">기출문맥 추출기</h1>
              <p className="text-xs font-semibold text-slate-500">별도 프로그램 · 엑셀 D~L열 연결 · {currentSourceMeta.badge}</p>
            </div>
            <span className="rounded-full bg-blue-50 px-2.5 py-1 text-xs font-black text-blue-700">Beta</span>
          </div>

          <div className="flex items-center gap-2">
            <button className="flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-bold text-slate-700">
              <HelpCircle className="h-4 w-4" />
              사용 방법
            </button>
            <button type="button" onClick={onSwitchMode} className="rounded-xl border border-blue-600 bg-blue-600 px-4 py-2 text-sm font-bold text-white">
              새 방식
            </button>
          </div>
        </div>
      </header>

      <main className="grid grid-cols-[250px_1fr]">
        <aside className="min-h-[calc(100vh-64px)] border-r border-slate-200 bg-white p-4">
          <nav className="space-y-2">
            {STEPS.map((step) => {
              const Icon = step.icon;
              const active = activeStep === step.id;

              return (
                <button
                  key={step.id}
                  type="button"
                  onClick={() => setActiveStep(step.id)}
                  className={cx(
                    "flex w-full items-center gap-3 rounded-xl px-4 py-3 text-left text-sm font-extrabold transition",
                    active ? "bg-blue-50 text-blue-700 ring-1 ring-blue-100" : "text-slate-600 hover:bg-slate-50"
                  )}
                >
                  <Icon className="h-5 w-5" />
                  {step.label}
                </button>
              );
            })}
          </nav>

          <div className="mt-8 rounded-2xl border border-blue-100 bg-blue-50 p-4 text-sm">
            <p className="font-black text-blue-700">DAY 기준</p>
            <p className="mt-2 leading-6 text-slate-700">
              DAY 1 = 1~50<br />
              DAY 2 = 51~100<br />
              DAY 3 = 101~150
            </p>
            <p className="mt-3 text-xs font-semibold text-slate-500">현재 단어 프로그램과 동일하게 50개 단어 = 1 DAY 기준입니다.</p>
          </div>

          <div className="mt-4 rounded-2xl border border-slate-200 bg-white p-4 text-xs font-bold text-slate-600">
            <p className="font-black text-slate-900">현재 상태</p>
            <p className="mt-2">단어: {words.length.toLocaleString()}개</p>
            <p>후보: {candidates.length.toLocaleString()}개</p>
            <p>사용: {selectedCount.toLocaleString()}개</p>
            <p>문제화 가능: {printableCandidates.length.toLocaleString()}개</p>
          </div>
        </aside>

        <section className="p-6">
          <div className="mb-6 flex items-center justify-between">
            <div>
              <h2 className="text-3xl font-black">{STEPS.find((item) => item.id === activeStep)?.label || "기출문맥 추출기"}</h2>
              <p className="mt-1 text-sm font-semibold text-slate-500">
                MVP 단어장 PDF와 기출문제 PDF를 구분하여 문맥 후보를 만들고, 사용 후보만 문제지/정답지로 출력합니다.
              </p>
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => moveStep(-1)}
                className="flex items-center gap-1 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-bold text-slate-700"
              >
                <ChevronLeft className="h-4 w-4" />
                이전
              </button>
              <button
                type="button"
                onClick={() => moveStep(1)}
                className="flex items-center gap-1 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-bold text-slate-700"
              >
                다음
                <ChevronRight className="h-4 w-4" />
              </button>
              <button
                type="button"
                onClick={() => {
                  setPages([]);
                  setCandidates([]);
                  setSelectedCandidateId("");
                  setProgressMessage("초기화 완료");
                  setTimeout(() => setProgressMessage(""), 1800);
                }}
                className="flex items-center gap-2 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-bold text-slate-700"
              >
                <RefreshCw className="h-4 w-4" />
                결과 초기화
              </button>
            </div>
          </div>

          {(errorMessage || progressMessage) && (
            <div
              className={cx(
                "mb-4 rounded-xl border px-4 py-3 text-sm font-bold",
                errorMessage ? "border-red-200 bg-red-50 text-red-700" : "border-blue-200 bg-blue-50 text-blue-700"
              )}
            >
              {errorMessage || progressMessage}
            </div>
          )}

          {activeStep === "upload" && (
            <UploadStep
              sourceMode={sourceMode}
              setSourceMode={(value) => {
                setSourceMode(value);
                setPages([]);
                setCandidates((prev) => prev.filter((item) => item.sourceMode === "excel-bank"));
                setSelectedCandidateId("");
                setProblemPdfFile(null);
                setPdfPreviewUrl("");
                setPdfPreviewError("");
              }}
              sourceModes={SOURCE_MODES}
              vocabFile={vocabFile}
              problemPdfFile={problemPdfFile}
              answerPdfFile={answerPdfFile}
              words={words}
              handleVocabularyUpload={handleVocabularyUpload}
              handleSourcePdfUpload={handleSourcePdfUpload}
              setAnswerPdfFile={setAnswerPdfFile}
            />
          )}

          {activeStep === "day" && (
            <DayStep
              dayOptions={dayOptions}
              selectedDayNos={selectedDayNos}
              setSelectedDayNos={setSelectedDayNos}
              selectedDayInfos={selectedDayInfos}
              selectedDayLabel={selectedDayLabel}
              selectedRangeWords={selectedRangeWords}
              rangeMode={rangeMode}
              setRangeMode={setRangeMode}
              difficulty={difficulty}
              setDifficulty={setDifficulty}
              minConfidence={minConfidence}
              setMinConfidence={setMinConfidence}
            />
          )}

          {activeStep === "extract" && (
            <ExtractStep
              sourceMode={sourceMode}
              currentSourceMeta={currentSourceMeta}
              vocabFile={vocabFile}
              problemPdfFile={problemPdfFile}
              selectedRangeWords={selectedRangeWords}
              selectedDayLabel={selectedDayLabel}
              difficulty={difficulty}
              minConfidence={minConfidence}
              extractionMode={extractionMode}
              setExtractionMode={setExtractionMode}
              loading={loading}
              handleExtract={handleExtract}
            />
          )}

          {activeStep === "review" && (
            <ReviewStep
              candidates={candidates}
              visibleCandidates={normalizedVisibleCandidates}
              selectedCandidate={selectedCandidate}
              selectedCandidateId={selectedCandidateId}
              setSelectedCandidateId={setSelectedCandidateId}
              selectedCount={selectedCount}
              excludedCount={excludedCount}
              notReadyCount={notReadyCount}
              updateCandidate={updateCandidate}
              updateVisibleCandidateSelection={updateVisibleCandidateSelection}
              setEditingCandidate={setEditingCandidate}
              pdfPreviewUrl={pdfPreviewUrl}
              pdfPreviewLoading={pdfPreviewLoading}
              pdfPreviewError={pdfPreviewError}
              pdfPreviewScale={pdfPreviewScale}
              pdfPreviewObjectUrl={pdfPreviewObjectUrl}
              setPdfPreviewScale={setPdfPreviewScale}
              handleSaveExcel={handleSaveExcel}
              handleExportPdf={handleExportPdf}
              handleDownloadTxt={handleDownloadTxt}
              pdfExporting={pdfExporting}
            />
          )}

          {activeStep === "generate" && (
            <GenerateStep
              settings={exportSettings}
              updateSetting={updateExportSetting}
              printableCandidates={printableCandidates}
              allPrintableCount={allPrintableCandidates.length}
              selectedDayLabel={selectedDayLabel}
              currentSourceMeta={currentSourceMeta}
              handleExportPdf={handleExportPdf}
              pdfExporting={pdfExporting}
              updateCandidateSourceExamName={updateCandidateSourceExamName}
              bulkSourceExamName={bulkSourceExamName}
              setBulkSourceExamName={setBulkSourceExamName}
              applyBulkSourceExamName={applyBulkSourceExamName}
            />
          )}

          {activeStep === "export" && (
            <ExportStep
              selectedCount={selectedCount}
              printableCount={printableCandidates.length}
              notReadyCount={notReadyCount}
              handleSaveExcel={handleSaveExcel}
              handleExportPdf={handleExportPdf}
              handleDownloadTxt={handleDownloadTxt}
              pdfExporting={pdfExporting}
            />
          )}
        </section>
      </main>

      {editingCandidate && (
        <EditCandidateModal
          candidate={editingCandidate}
          setCandidate={setEditingCandidate}
          onClose={() => setEditingCandidate(null)}
          onApply={applyEditingCandidate}
        />
      )}
    </div>
  );
}

function UploadStep({
  sourceMode,
  setSourceMode,
  sourceModes,
  vocabFile,
  problemPdfFile,
  answerPdfFile,
  words,
  handleVocabularyUpload,
  handleSourcePdfUpload,
  setAnswerPdfFile,
}) {
  return (
    <div className="space-y-6">
      <div className="grid grid-cols-2 gap-4">
        {sourceModes.map((mode) => {
          const active = sourceMode === mode.id;

          return (
            <button
              key={mode.id}
              type="button"
              onClick={() => setSourceMode(mode.id)}
              className={cx(
                "rounded-2xl border p-5 text-left transition",
                active ? "border-blue-500 bg-blue-50 ring-2 ring-blue-100" : "border-slate-200 bg-white hover:bg-slate-50"
              )}
            >
              <div className="flex items-center justify-between">
                <p className="text-xl font-black">{mode.title}</p>
                <span className={cx("rounded-full px-3 py-1 text-xs font-black", active ? "bg-blue-600 text-white" : "bg-slate-100 text-slate-600")}>
                  {mode.badge}
                </span>
              </div>
              <p className="mt-3 text-sm font-semibold leading-6 text-slate-600">{mode.desc}</p>
            </button>
          );
        })}
      </div>

      <div className="grid grid-cols-3 gap-4">
        <UploadCard
          title="1. 엑셀 단어장 업로드"
          file={vocabFile}
          accept=".xlsx,.xls,.csv"
          icon={<FileSpreadsheet className="h-8 w-8 text-green-600" />}
          helper={words.length ? `${words.length.toLocaleString()}개 단어 인식` : "A열 번호 / B열 단어 / C열 뜻 기준"}
          onChange={handleVocabularyUpload}
        />

        <UploadCard
          title={sourceMode === "mvp" ? "2. MVP 단어장 PDF 업로드" : "2. 기출문제 PDF 업로드"}
          file={problemPdfFile}
          accept=".pdf"
          icon={<FileText className="h-8 w-8 text-red-600" />}
          helper={sourceMode === "mvp" ? "MVP PDF도 기출 PDF와 동일하게 서버 Vision API 흐름으로 처리합니다." : "기출 PDF도 서버 Vision API 흐름으로 처리합니다."}
          onChange={handleSourcePdfUpload}
        />

        <UploadCard
          title="3. 해설편 PDF 업로드"
          file={answerPdfFile}
          accept=".pdf"
          icon={<FileText className="h-8 w-8 text-blue-600" />}
          helper="선택 사항 · 1차 버전에서는 보관만 합니다."
          onChange={setAnswerPdfFile}
        />
      </div>

      {sourceMode === "mvp" && (
        <div className="rounded-2xl border border-amber-200 bg-amber-50 p-5">
          <p className="font-black text-amber-800">MVP PDF 모드 안내</p>
          <p className="mt-2 text-sm font-semibold leading-6 text-amber-900">
            MVP PDF도 기출문제 PDF와 동일하게 서버 Vision API 기준으로 처리합니다.
            React에서 PDF 페이지를 이미지로 렌더링한 뒤 서버 API로 보내고, 서버에서 Vision 분석 결과를 JSON으로 반환받습니다.
            MVP/기출 구분으로 추출을 막지 않으며, 차이는 Vision 프롬프트와 출처 표시 정도만 유지합니다.
          </p>
        </div>
      )}
    </div>
  );
}

function DayStep({
  dayOptions,
  selectedDayNos,
  setSelectedDayNos,
  selectedDayInfos,
  selectedDayLabel,
  selectedRangeWords,
  rangeMode,
  setRangeMode,
  difficulty,
  setDifficulty,
  minConfidence,
  setMinConfidence,
}) {
  const toggleDay = (dayNo) => {
    setSelectedDayNos((prev) => {
      const current = Array.isArray(prev) ? prev : [];
      if (current.includes(dayNo)) {
        const next = current.filter((item) => item !== dayNo);
        return next.length ? next : [dayNo];
      }
      return [...current, dayNo].sort((a, b) => a - b);
    });
  };

  return (
    <div className="grid grid-cols-[1fr_1.2fr] gap-4">
      <div className="rounded-2xl border border-blue-100 bg-blue-50 p-5">
        <p className="text-lg font-black text-slate-900">DAY 규칙 안내</p>
        <p className="mt-3 text-lg font-black text-blue-700">DAY 1 = 1~50, DAY 2 = 51~100, DAY 3 = 101~150 ...</p>
        <p className="mt-3 text-sm font-semibold leading-6 text-slate-600">
          여러 DAY를 동시에 선택할 수 있습니다. 범위는 선택된 각 DAY마다 동일하게 적용됩니다.
        </p>
        <div className="mt-4 rounded-xl bg-white/80 p-4 text-sm font-bold text-slate-700">
          현재 선택: {selectedDayLabel}<br />
          선택 DAY 수: {selectedDayInfos.length.toLocaleString()}개<br />
          추출 대상 단어: {selectedRangeWords.length.toLocaleString()}개
        </div>
      </div>

      <div className="rounded-2xl border border-slate-200 bg-white p-5">
        <div className="mb-3 flex items-center justify-between gap-2">
          <p className="font-black text-slate-900">DAY 다중 선택</p>
          <button
            type="button"
            onClick={() => setSelectedDayNos(dayOptions.map((day) => day.dayNo))}
            className="rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-black text-slate-700 hover:bg-slate-50"
          >
            전체 선택
          </button>
        </div>

        <div className="flex max-h-[250px] flex-wrap gap-2 overflow-auto">
          {dayOptions.map((day) => {
            const active = selectedDayNos.includes(day.dayNo);
            return (
              <button
                key={day.dayNo}
                type="button"
                onClick={() => toggleDay(day.dayNo)}
                className={cx(
                  "rounded-xl border px-4 py-3 text-sm font-black",
                  active
                    ? "border-blue-600 bg-blue-600 text-white"
                    : "border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
                )}
              >
                <span className="block">DAY {day.dayNo}</span>
                <span className="text-xs opacity-80">{day.startNo} ~ {day.endNo}</span>
              </button>
            );
          })}
        </div>

        <div className="mt-4 grid grid-cols-3 gap-3">
          <SelectField label="범위" value={rangeMode} onChange={setRangeMode}>
            <option value="1-10">각 DAY 1~10번 단어</option>
            <option value="1-20">각 DAY 1~20번 단어</option>
            <option value="1-30">각 DAY 1~30번 단어</option>
            <option value="1-50">각 DAY 1~50번 단어</option>
            <option value="all">선택 DAY 전체</option>
          </SelectField>

          <SelectField label="보기 난이도" value={difficulty} onChange={setDifficulty}>
            <option value="easy">쉬움</option>
            <option value="normal">보통</option>
            <option value="hard">어려움</option>
            <option value="extreme">최고난도</option>
          </SelectField>

          <SelectField label="최소 인식 기준" value={minConfidence} onChange={setMinConfidence}>
            <option value="주의">주의 이상</option>
            <option value="중">중 이상</option>
            <option value="상">상 이상</option>
            <option value="최상">최상만</option>
          </SelectField>
        </div>

        {minConfidence === "최상" ? (
          <div className="mt-4 rounded-xl border border-emerald-200 bg-emerald-50 p-3 text-xs font-bold leading-5 text-emerald-700">
            최상 기준은 인식이 매우 확실한 후보만 남기므로, 추출되는 문제가 적을 수 있습니다.
          </div>
        ) : null}
      </div>
    </div>
  );
}
function ExtractStep({
  sourceMode,
  currentSourceMeta,
  vocabFile,
  problemPdfFile,
  selectedRangeWords,
  selectedDayLabel,
  difficulty,
  minConfidence,
  extractionMode,
  setExtractionMode,
  loading,
  handleExtract,
}) {
  const selectedExtractionMode = EXTRACTION_MODES.find((item) => item.id === extractionMode) || EXTRACTION_MODES[0];

  return (
    <div className="grid grid-cols-[1.1fr_0.9fr] gap-4">
      <div className="rounded-2xl border border-slate-200 bg-white p-6">
        <div className="flex items-start justify-between gap-4">
          <div>
            <p className="text-sm font-black text-blue-700">{currentSourceMeta.badge}</p>
            <h3 className="mt-1 text-2xl font-black">{currentSourceMeta.title} 추출</h3>
            <p className="mt-2 text-sm font-semibold leading-6 text-slate-600">{currentSourceMeta.desc}</p>
          </div>
          <Search className="h-8 w-8 text-blue-600" />
        </div>

        <div className="mt-6 grid grid-cols-2 gap-3 text-sm font-bold">
          <InfoCard label="엑셀 단어장" value={vocabFile?.name || "미업로드"} />
          <InfoCard label={sourceMode === "mvp" ? "MVP PDF" : "기출문제 PDF"} value={problemPdfFile?.name || "미업로드"} />
          <InfoCard label="선택 DAY" value={selectedDayLabel} />
          <InfoCard label="추출 대상" value={`${selectedRangeWords.length.toLocaleString()}개 단어`} />
          <InfoCard label="보기 난이도" value={difficulty} />
          <InfoCard label="최소 기준" value={minConfidence} />
        </div>

        <div className="mt-5 rounded-2xl border border-blue-100 bg-blue-50 p-4">
          <SelectField label="추출 방식" value={extractionMode} onChange={setExtractionMode}>
            {EXTRACTION_MODES.map((mode) => (
              <option key={mode.id} value={mode.id}>
                {mode.title}
              </option>
            ))}
          </SelectField>
          <p className="mt-2 text-xs font-bold leading-5 text-blue-700">
            {selectedExtractionMode.desc}
          </p>
        </div>

        <button
          type="button"
          onClick={handleExtract}
          disabled={loading}
          className="mt-6 flex w-full items-center justify-center gap-2 rounded-xl bg-blue-600 px-5 py-3 text-base font-black text-white hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-300"
        >
          {loading ? <Loader2 className="h-5 w-5 animate-spin" /> : <Play className="h-5 w-5" />}
          {currentSourceMeta.title} 문맥 추출 시작
        </button>
      </div>

      <div className="rounded-2xl border border-slate-200 bg-white p-6">
        <p className="text-lg font-black">추출 방식 안내</p>
        <ul className="mt-4 space-y-3 text-sm font-semibold leading-6 text-slate-600">
          <li>· 기본값은 Vision API 우선 + OCR 보조입니다.</li>
          <li>· MVP PDF는 단어장 구조를 Vision API로 먼저 분석합니다.</li>
          <li>· OCR 텍스트 레이어는 페이지 탐색/누락 보완/백업 용도로만 사용합니다.</li>
          <li>· MVP 모드에서는 뜻/해석/발음기호/파생어가 아닌 영어 예문 한 문장만 문제화합니다.</li>
          <li>· OCR 깨짐 문자가 섞인 텍스트는 문제 본문으로 사용하지 않습니다.</li>
          <li>· 선택한 여러 DAY와 범위에 해당하는 단어만 검색합니다.</li>
        </ul>
      </div>
    </div>
  );
}
function ReviewStep({
  candidates,
  visibleCandidates,
  selectedCandidate,
  selectedCandidateId,
  setSelectedCandidateId,
  selectedCount,
  excludedCount,
  notReadyCount,
  updateCandidate,
  updateVisibleCandidateSelection,
  setEditingCandidate,
  pdfPreviewUrl,
  pdfPreviewLoading,
  pdfPreviewError,
  pdfPreviewScale,
  pdfPreviewObjectUrl,
  setPdfPreviewScale,
  handleSaveExcel,
  handleExportPdf,
  handleDownloadTxt,
  pdfExporting,
}) {
  return (
    <div className="grid grid-cols-[340px_1fr] gap-4">
      <div className="rounded-2xl border border-slate-200 bg-white">
        <div className="border-b border-slate-200 p-4">
          <div className="flex items-start justify-between gap-3">
            <div>
              <p className="font-black">후보 목록 ({visibleCandidates.length}개)</p>
              <p className="mt-1 text-xs font-semibold text-slate-500">
                전체 {candidates.length}개 · 사용 {selectedCount}개 · 제외 {excludedCount}개 · 문제화 불가 {notReadyCount}개
              </p>
            </div>
            <Filter className="h-5 w-5 shrink-0 text-slate-400" />
          </div>

          <div className="mt-3 grid grid-cols-2 gap-2">
            <button
              type="button"
              onClick={() => updateVisibleCandidateSelection(true)}
              disabled={!visibleCandidates.length}
              className="rounded-lg border border-blue-200 bg-blue-50 px-3 py-2 text-xs font-black text-blue-700 hover:bg-blue-100 disabled:cursor-not-allowed disabled:opacity-50"
            >
              전체 체크
            </button>
            <button
              type="button"
              onClick={() => updateVisibleCandidateSelection(false)}
              disabled={!visibleCandidates.length}
              className="rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs font-black text-slate-700 hover:bg-slate-50 disabled:cursor-not-allowed disabled:opacity-50"
            >
              전체 체크 해제
            </button>
          </div>
        </div>

        <div className="max-h-[720px] overflow-auto p-3">
          {!visibleCandidates.length ? (
            <div className="rounded-xl border border-dashed border-slate-300 p-6 text-center text-sm font-semibold text-slate-500">
              아직 추출된 후보가 없습니다.
            </div>
          ) : (
            visibleCandidates.map((candidate) => (
              <div
                key={candidate.id}
                className={cx(
                  "mb-3 rounded-xl border p-4 text-left transition",
                  selectedCandidateId === candidate.id
                    ? "border-blue-500 bg-blue-50"
                    : "border-slate-200 bg-white hover:bg-slate-50",
                  candidate.excluded || !candidate.selected ? "opacity-55" : ""
                )}
              >
                <div className="flex items-start gap-3">
                  <input
                    type="checkbox"
                    checked={candidate.selected && !candidate.excluded}
                    onChange={(event) => updateCandidate(candidate.id, { selected: event.target.checked, excluded: false })}
                    className="mt-1 h-4 w-4"
                  />
                  <button type="button" onClick={() => setSelectedCandidateId(candidate.id)} className="min-w-0 flex-1 text-left">
                    <div>
                      <p className="text-lg font-black text-blue-700">{candidate.word}</p>
                      <p className="mt-1 text-xs font-bold text-slate-500">
                        DAY {candidate.dayNo} · {candidate.sourceType || candidate.sourceLabel} · P.{candidate.pageNo}
                      </p>
                    </div>
                  </button>
                </div>
              </div>
            ))
          )}
        </div>
      </div>

      <div className="rounded-2xl border border-slate-200 bg-white p-6">
        {!selectedCandidate ? (
          <div className="flex min-h-[520px] items-center justify-center rounded-2xl border border-dashed border-slate-300 text-sm font-bold text-slate-500">
            후보를 선택하면 원문 문맥과 빈칸 문제 미리보기가 표시됩니다.
          </div>
        ) : (
          <>
            <div className="flex items-start justify-between gap-4">
              <div>
                <p className="text-sm font-black text-blue-700">DAY {selectedCandidate.dayNo}</p>
                <h3 className="mt-1 text-3xl font-black">
                  {selectedCandidate.word}
                  <span className="mx-3 text-slate-300">/</span>
                  <span className="text-lg text-slate-700">{selectedCandidate.meaning}</span>
                </h3>
                <p className="mt-2 text-sm font-bold text-slate-500">
                  출처: {selectedCandidate.sourceType || selectedCandidate.sourceLabel} / PDF p.{selectedCandidate.pageNo}
                </p>
              </div>
              <span
                className={cx(
                  "rounded-full px-3 py-1.5 text-sm font-black",
                  selectedCandidate.problemReady ? "bg-green-50 text-green-700" : "bg-red-50 text-red-700"
                )}
              >
                {selectedCandidate.problemReady ? `문제화 가능 · ${selectedCandidate.confidence}` : "문제화 불가"}
              </span>
            </div>

            <PreviewBlock title="원문 문맥" text={selectedCandidate.contextText} highlightWord={selectedCandidate.word} />

            {selectedCandidate.translation ? (
              <div className="mt-4 rounded-2xl border border-green-100 bg-green-50 p-4">
                <p className="font-black text-green-700">해석</p>
                <p className="mt-2 text-sm font-semibold leading-6 text-slate-700">{selectedCandidate.translation}</p>
              </div>
            ) : null}

            <QuestionPreview candidate={selectedCandidate} />

            <PdfPagePreview
              pageNo={selectedCandidate.pageNo}
              imageUrl={pdfPreviewUrl}
              loading={pdfPreviewLoading}
              error={pdfPreviewError}
              scale={pdfPreviewScale}
              pdfFileUrl={pdfPreviewObjectUrl}
              highlightBoxes={selectedCandidate.highlightBoxes || []}
              onZoomIn={() => setPdfPreviewScale((prev) => Math.min(2.2, Number((prev + 0.2).toFixed(2))))}
              onZoomOut={() => setPdfPreviewScale((prev) => Math.max(0.8, Number((prev - 0.2).toFixed(2))))}
            />

            <div className="mt-5 grid grid-cols-3 gap-3">
              <button
                type="button"
                onClick={() => updateCandidate(selectedCandidate.id, { selected: true, excluded: false })}
                className="flex items-center justify-center gap-2 rounded-xl bg-blue-600 px-4 py-3 font-black text-white hover:bg-blue-700"
              >
                <Check className="h-5 w-5" />
                사용하기
              </button>
              <button
                type="button"
                onClick={() => updateCandidate(selectedCandidate.id, { selected: false, excluded: true })}
                className="flex items-center justify-center gap-2 rounded-xl border border-red-200 bg-white px-4 py-3 font-black text-red-600 hover:bg-red-50"
              >
                <Trash2 className="h-5 w-5" />
                제외하기
              </button>
              <button
                type="button"
                onClick={() => setEditingCandidate({ ...selectedCandidate })}
                className="flex items-center justify-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-3 font-black text-slate-700 hover:bg-slate-50"
              >
                <Pencil className="h-5 w-5" />
                직접 수정
              </button>
            </div>

            <div className="mt-5 grid grid-cols-4 gap-3">
              <button
                type="button"
                onClick={handleSaveExcel}
                className="flex items-center justify-center gap-2 rounded-xl border border-green-200 bg-green-50 px-3 py-3 text-sm font-black text-green-700 hover:bg-green-100"
              >
                <FileSpreadsheet className="h-5 w-5" />
                엑셀 저장
              </button>
              <button
                type="button"
                onClick={() => handleExportPdf("question")}
                disabled={Boolean(pdfExporting)}
                className="flex items-center justify-center gap-2 rounded-xl border border-blue-200 bg-blue-50 px-3 py-3 text-sm font-black text-blue-700 hover:bg-blue-100 disabled:cursor-not-allowed disabled:opacity-60"
              >
                {pdfExporting === "question" ? <Loader2 className="h-5 w-5 animate-spin" /> : <FileText className="h-5 w-5" />}
                문제지 인쇄
              </button>
              <button
                type="button"
                onClick={() => handleExportPdf("answer")}
                disabled={Boolean(pdfExporting)}
                className="flex items-center justify-center gap-2 rounded-xl border border-purple-200 bg-purple-50 px-3 py-3 text-sm font-black text-purple-700 hover:bg-purple-100 disabled:cursor-not-allowed disabled:opacity-60"
              >
                {pdfExporting === "answer" ? <Loader2 className="h-5 w-5 animate-spin" /> : <Printer className="h-5 w-5" />}
                정답지 인쇄
              </button>
              <button
                type="button"
                onClick={handleDownloadTxt}
                className="flex items-center justify-center gap-2 rounded-xl border border-slate-200 bg-white px-3 py-3 text-sm font-black text-slate-700 hover:bg-slate-50"
              >
                <Download className="h-5 w-5" />
                TXT
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

function GenerateStep({
  settings,
  updateSetting,
  printableCandidates,
  allPrintableCount,
  selectedDayLabel,
  currentSourceMeta,
  handleExportPdf,
  pdfExporting,
  updateCandidateSourceExamName,
  bulkSourceExamName,
  setBulkSourceExamName,
  applyBulkSourceExamName,
}) {
  const previewWordBankOptions = useMemo(() => {
    return buildWordBankOptionsFromCandidates(printableCandidates);
  }, [printableCandidates]);

  const questionOutputType = settings.questionOutputType || "multipleChoice";
  const isWordBankOutput = questionOutputType === "wordBank";
  const isReplacementOutput = questionOutputType === "replacement" || questionOutputType === "contextReplacement";
  const isMultipleChoiceOutput = !isWordBankOutput && !isReplacementOutput;

  const limitedMessage = settings.questionCountMode !== "all" && printableCandidates.length < allPrintableCount
    ? `${allPrintableCount.toLocaleString()}개 중 ${printableCandidates.length.toLocaleString()}개만 생성됩니다.`
    : allPrintableCount < (Number(settings.questionCount) || 0) && settings.questionCountMode !== "all"
      ? "선택된 문제화 가능 후보가 설정한 문제 수보다 적어 가능한 문제 수만 생성됩니다."
      : "";

  return (
    <div className="grid grid-cols-[420px_1fr] gap-4">
      <div className="rounded-2xl border border-slate-200 bg-white p-5">
        <div className="mb-4 flex items-center gap-2">
          <Settings className="h-5 w-5 text-blue-600" />
          <p className="text-lg font-black">문제지/정답지 출력 설정</p>
        </div>

        <div className="mb-4 rounded-2xl border border-blue-100 bg-blue-50 p-3">
          <p className="text-sm font-black text-blue-800">출제 학교/시험명 일괄 적용</p>
          <div className="mt-2 grid grid-cols-[1fr_auto] gap-2">
            <input
              type="text"
              value={bulkSourceExamName}
              onChange={(event) => setBulkSourceExamName(event.target.value)}
              placeholder="예: 2024학년도 한양대"
              className="rounded-xl border border-blue-100 bg-white px-3 py-2 text-sm font-bold outline-none focus:border-blue-400"
            />
            <button
              type="button"
              onClick={applyBulkSourceExamName}
              className="rounded-xl bg-blue-600 px-4 py-2 text-sm font-black text-white hover:bg-blue-700"
            >
              전체 적용
            </button>
          </div>
          <p className="mt-2 text-xs font-bold leading-5 text-blue-700">
            문제지에는 자동 축약 표기, 정답지에는 입력한 전체 문구가 표시됩니다.
          </p>
        </div>

        <div className="space-y-4">
          <div>
            <p className="mb-2 text-xs font-black text-slate-500">문제 유형</p>
            <div className="grid grid-cols-3 gap-2">
              <button
                type="button"
                onClick={() => updateSetting("questionOutputType", "multipleChoice")}
                className={cx(
                  "rounded-xl border px-3 py-3 text-sm font-black transition-all",
                  isMultipleChoiceOutput
                    ? "border-blue-500 bg-blue-50 text-blue-700 shadow-sm"
                    : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
                )}
              >
                4지선다형
                <span className="mt-1 block text-[11px] font-bold opacity-80">각 문항별 보기</span>
              </button>
              <button
                type="button"
                onClick={() => updateSetting("questionOutputType", "wordBank")}
                className={cx(
                  "rounded-xl border px-3 py-3 text-sm font-black transition-all",
                  isWordBankOutput
                    ? "border-purple-500 bg-purple-50 text-purple-700 shadow-sm"
                    : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
                )}
              >
                보기 선택형
                <span className="mt-1 block text-[11px] font-bold opacity-80">상단 공통 보기</span>
              </button>
              <button
                type="button"
                onClick={() => updateSetting("questionOutputType", "replacement")}
                className={cx(
                  "rounded-xl border px-3 py-3 text-sm font-black transition-all",
                  isReplacementOutput
                    ? "border-emerald-500 bg-emerald-50 text-emerald-700 shadow-sm"
                    : "border-slate-200 bg-white text-slate-600 hover:bg-slate-50"
                )}
              >
                문맥 교체형
                <span className="mt-1 block text-[11px] font-bold opacity-80">밑줄 단어 교체</span>
              </button>
            </div>
          </div>

          <TextInput label="문제지 제목" value={settings.title} onChange={(value) => updateSetting("title", value)} />
          <TextInput label="문제지 상단 표시명" value={settings.testSourceLabel} onChange={(value) => updateSetting("testSourceLabel", value)} placeholder="예: 국민대 기출 / MVP 예문" />
          <TextInput label="지시문" value={settings.subTitle} onChange={(value) => updateSetting("subTitle", value)} />
          <TextInput label="정답지 제목" value={settings.answerTitle} onChange={(value) => updateSetting("answerTitle", value)} />

          <div className="grid grid-cols-2 gap-3">
            <SelectField label="생성할 문제 수" value={settings.questionCountMode} onChange={(value) => updateSetting("questionCountMode", value)}>
              <option value="all">선택 후보 전체</option>
              <option value="5">5문제</option>
              <option value="10">10문제</option>
              <option value="15">15문제</option>
              <option value="20">20문제</option>
              <option value="30">30문제</option>
              <option value="custom">직접 입력</option>
            </SelectField>
            <NumberInput
              label="직접 입력 문제 수"
              value={settings.questionCount}
              min={1}
              max={200}
              step={1}
              onChange={(value) => updateSetting("questionCount", value)}
            />
          </div>

          <div className="grid grid-cols-2 gap-3">
            <SelectField label="레이아웃" value={settings.layoutMode} onChange={(value) => updateSetting("layoutMode", value)}>
              <option value="one">1단</option>
              <option value="two">2단</option>
            </SelectField>
            <NumberInput label="문맥 표시 길이" value={settings.contextMaxLength} min={120} max={2000} step={50} onChange={(value) => updateSetting("contextMaxLength", value)} />
          </div>

          <div className="grid grid-cols-3 gap-3">
            <NumberInput label="문제 글자" value={settings.questionFontSize} min={8} max={18} step={0.5} onChange={(value) => updateSetting("questionFontSize", value)} />
            <NumberInput label="문제 줄간격" value={settings.questionLineHeight} min={1.1} max={2.4} step={0.05} onChange={(value) => updateSetting("questionLineHeight", value)} />
            <NumberInput label="문항 간격" value={settings.questionItemGap} min={0} max={45} step={1} onChange={(value) => updateSetting("questionItemGap", value)} />
          </div>

          <div className="grid grid-cols-3 gap-3">
            <NumberInput label="정답 글자" value={settings.answerFontSize} min={8} max={18} step={0.5} onChange={(value) => updateSetting("answerFontSize", value)} />
            <NumberInput label="정답 줄간격" value={settings.answerLineHeight} min={1.1} max={2.4} step={0.05} onChange={(value) => updateSetting("answerLineHeight", value)} />
            <NumberInput label="정답 간격" value={settings.answerItemGap} min={0} max={35} step={1} onChange={(value) => updateSetting("answerItemGap", value)} />
          </div>

          <div className="grid grid-cols-2 gap-2">
            <CheckToggle label="날짜 표시" checked={settings.showDate} onChange={(value) => updateSetting("showDate", value)} />
            <CheckToggle label="DAY 표시" checked={settings.showDay} onChange={(value) => updateSetting("showDay", value)} />
            <CheckToggle label="문제 수 표시" checked={settings.showQuestionCount} onChange={(value) => updateSetting("showQuestionCount", value)} />
            <CheckToggle label="문제지 상단 표시명" checked={settings.showQuestionSourceLabel} onChange={(value) => updateSetting("showQuestionSourceLabel", value)} />
            <CheckToggle label="정답지 출처 표시" checked={settings.showAnswerSource} onChange={(value) => updateSetting("showAnswerSource", value)} />
            <CheckToggle label="정답지 페이지 표시" checked={settings.showAnswerPageNo} onChange={(value) => updateSetting("showAnswerPageNo", value)} />
            <CheckToggle label="해석 표시" checked={settings.showTranslation} onChange={(value) => updateSetting("showTranslation", value)} />
            <CheckToggle label="뜻 표시" checked={settings.showMeaning} onChange={(value) => updateSetting("showMeaning", value)} />
            <CheckToggle label="메모 표시" checked={settings.showMemo} onChange={(value) => updateSetting("showMemo", value)} />
          </div>
        </div>

        {limitedMessage ? (
          <div className="mt-4 rounded-xl border border-amber-200 bg-amber-50 p-3 text-xs font-bold leading-5 text-amber-700">
            {limitedMessage}
          </div>
        ) : null}

        <div className="mt-5 grid grid-cols-2 gap-3">
          <button
            type="button"
            onClick={() => handleExportPdf("question")}
            disabled={Boolean(pdfExporting)}
            className="flex items-center justify-center gap-2 rounded-xl bg-blue-600 px-4 py-3 font-black text-white hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-300"
          >
            {pdfExporting === "question" ? <Loader2 className="h-5 w-5 animate-spin" /> : <Printer className="h-5 w-5" />}
            문제지 인쇄 / PDF 저장
          </button>
          <button
            type="button"
            onClick={() => handleExportPdf("answer")}
            disabled={Boolean(pdfExporting)}
            className="flex items-center justify-center gap-2 rounded-xl bg-purple-600 px-4 py-3 font-black text-white hover:bg-purple-700 disabled:cursor-not-allowed disabled:bg-purple-300"
          >
            {pdfExporting === "answer" ? <Loader2 className="h-5 w-5 animate-spin" /> : <Printer className="h-5 w-5" />}
            정답지 인쇄 / PDF 저장
          </button>
        </div>
      </div>

      <div className="rounded-2xl border border-slate-200 bg-white p-5">
        <div className="mb-4 flex items-center justify-between">
          <div>
            <p className="text-lg font-black">문제지 미리보기 데이터</p>
            <p className="mt-1 text-sm font-semibold text-slate-500">
              {selectedDayLabel} · {currentSourceMeta.badge} · 출력 예정 {printableCandidates.length}문항 / 문제화 가능 {allPrintableCount}문항
            </p>
          </div>
        </div>

        {!printableCandidates.length ? (
          <div className="flex min-h-[420px] items-center justify-center rounded-2xl border border-dashed border-slate-300 text-sm font-bold text-slate-500">
            문제지로 만들 수 있는 사용 후보가 없습니다.
          </div>
        ) : isWordBankOutput ? (
          <div className="max-h-[760px] overflow-auto pr-2">
            <div className="mb-4 rounded-2xl border border-purple-100 bg-purple-50 p-4">
              <p className="font-black text-purple-800">{getWordBankGuideText()}</p>
              <div className="mt-3 grid grid-cols-5 gap-2 text-sm font-black text-purple-900">
                {previewWordBankOptions.map((word, index) => (
                  <p key={`${word}-${index}`} className="truncate rounded-lg bg-white px-2 py-1">
                    {toCircleNumber(index + 1)} {word}
                  </p>
                ))}
              </div>
            </div>

            <div className="space-y-4">
              {printableCandidates.map((item, index) => (
                <div key={item.id} className="rounded-2xl border border-slate-200 bg-slate-50 p-4">
                  <div className="flex items-center justify-between gap-3">
                    <p className="font-black text-blue-700">{index + 1}.</p>
                    {item.sourceExamName ? (
                      <p className="text-xs font-black text-blue-700">[{getShortSourceExamLabel(item.sourceExamName)}]</p>
                    ) : null}
                  </div>
                  <div className="mt-2 grid grid-cols-[120px_1fr] items-center gap-2">
                    <p className="text-xs font-black text-slate-500">출제 학교</p>
                    <input
                      type="text"
                      value={item.sourceExamName || ""}
                      onChange={(event) => updateCandidateSourceExamName(item.id, event.target.value)}
                      placeholder="예: 2024학년도 한양대"
                      className="rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-bold outline-none focus:border-blue-400"
                    />
                  </div>
                  <p
                    className="mt-3 whitespace-pre-wrap break-words rounded-xl bg-white p-3 text-sm font-semibold leading-6 text-slate-800"
                    style={{ wordBreak: "keep-all" }}
                  >
                    {getQuestionBodyText(item)}
                  </p>
                </div>
              ))}
            </div>
          </div>
        ) : isReplacementOutput ? (
          <div className="max-h-[760px] space-y-4 overflow-auto pr-2">
            {printableCandidates.map((item, index) => {
              const replacementParts = buildReplacementQuestionParts(item);
              const hasReplacementWord = Boolean(replacementParts.underlinedWord);

              return (
                <div key={item.id} className="rounded-2xl border border-slate-200 bg-slate-50 p-4">
                  <div className="flex items-center justify-between gap-3">
                    <p className="font-black text-blue-700">{index + 1}.</p>
                    {item.sourceExamName ? (
                      <p className="text-xs font-black text-blue-700">[{getShortSourceExamLabel(item.sourceExamName)}]</p>
                    ) : null}
                  </div>
                  <div className="mt-2 grid grid-cols-[120px_1fr] items-center gap-2">
                    <p className="text-xs font-black text-slate-500">출제 학교</p>
                    <input
                      type="text"
                      value={item.sourceExamName || ""}
                      onChange={(event) => updateCandidateSourceExamName(item.id, event.target.value)}
                      placeholder="예: 2024학년도 한양대"
                      className="rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-bold outline-none focus:border-blue-400"
                    />
                  </div>
                  <p
                    className="mt-3 whitespace-pre-wrap break-words rounded-xl bg-white p-3 text-sm font-semibold leading-6 text-slate-800"
                    style={{ wordBreak: "keep-all" }}
                  >
                    {hasReplacementWord ? <ReplacementQuestionText candidate={item} /> : getQuestionBodyText(item)}
                  </p>
                  {hasReplacementWord ? (
                    <p className="mt-2 text-sm font-black text-blue-700">
                      {getReplacementGuideText()}
                    </p>
                  ) : null}
                  <div className="mt-3 grid grid-cols-2 gap-2 text-sm font-bold text-slate-700">
                    {(item.options || []).slice(0, 4).map((option, optionIndex) => (
                      <p key={`${item.id}-${optionIndex}`}>{toCircleNumber(optionIndex + 1)} {option}</p>
                    ))}
                  </div>
                </div>
              );
            })}
          </div>
        ) : (
          <div className="max-h-[760px] space-y-4 overflow-auto pr-2">
            {printableCandidates.map((item, index) => (
              <div key={item.id} className="rounded-2xl border border-slate-200 bg-slate-50 p-4">
                <div className="flex items-center justify-between gap-3">
                  <p className="font-black text-blue-700">{index + 1}. {settings.subTitle}</p>
                  {item.sourceExamName ? (
                    <p className="text-xs font-black text-blue-700">[{getShortSourceExamLabel(item.sourceExamName)}]</p>
                  ) : null}
                </div>
                <div className="mt-2 grid grid-cols-[120px_1fr] items-center gap-2">
                  <p className="text-xs font-black text-slate-500">출제 학교</p>
                  <input
                    type="text"
                    value={item.sourceExamName || ""}
                    onChange={(event) => updateCandidateSourceExamName(item.id, event.target.value)}
                    placeholder="예: 2024학년도 한양대"
                    className="rounded-xl border border-slate-200 bg-white px-3 py-2 text-xs font-bold outline-none focus:border-blue-400"
                  />
                </div>
                <p
                  className="mt-3 whitespace-pre-wrap break-words rounded-xl bg-white p-3 text-sm font-semibold leading-6 text-slate-800"
                  style={{ wordBreak: "keep-all" }}
                >
                  {getQuestionBodyText(item)}
                </p>
                <div className="mt-3 grid grid-cols-2 gap-2 text-sm font-bold text-slate-700">
                  {(item.options || []).slice(0, 4).map((option, optionIndex) => (
                    <p key={`${item.id}-${optionIndex}`}>{toCircleNumber(optionIndex + 1)} {option}</p>
                  ))}
                </div>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}
function ExportStep({
  selectedCount,
  printableCount,
  notReadyCount,
  handleSaveExcel,
  handleExportPdf,
  handleDownloadTxt,
  pdfExporting,
}) {
  return (
    <div className="grid grid-cols-3 gap-4">
      <ActionCard
        title="엑셀 D~L열 저장"
        desc="A~C열은 유지하고 D열부터 추출 문맥/해석/출처/빈칸문제/보기/정답/확실도/메모를 저장합니다."
        icon={<FileSpreadsheet className="h-8 w-8 text-green-600" />}
        buttonText="엑셀 다운로드"
        onClick={handleSaveExcel}
      />

      <ActionCard
        title="문제지 인쇄 / PDF 저장"
        desc={`사용 후보 ${selectedCount}개 중 문제화 가능한 ${printableCount}개만 문제지에 포함합니다.`}
        icon={<Printer className="h-8 w-8 text-blue-600" />}
        buttonText={pdfExporting === "question" ? "준비 중..." : "문제지 인쇄"}
        onClick={() => handleExportPdf("question")}
        disabled={Boolean(pdfExporting)}
      />

      <ActionCard
        title="정답지 인쇄 / TXT"
        desc={`문제화 불가 후보 ${notReadyCount}개는 제외됩니다. TXT 샘플도 함께 저장할 수 있습니다.`}
        icon={<Printer className="h-8 w-8 text-purple-600" />}
        buttonText={pdfExporting === "answer" ? "준비 중..." : "정답지 인쇄"}
        onClick={() => handleExportPdf("answer")}
        disabled={Boolean(pdfExporting)}
        secondaryText="TXT 샘플 저장"
        onSecondaryClick={handleDownloadTxt}
      />
    </div>
  );
}
function UploadCard({ title, file, accept, icon, helper, onChange }) {
  return (
    <div className="rounded-2xl border border-slate-200 bg-white p-5 shadow-sm">
      <div className="mb-4 flex items-center justify-between">
        <p className="font-black">{title}</p>
        {file ? <Check className="h-5 w-5 text-green-600" /> : null}
      </div>

      <div className="flex items-center gap-3">
        <div className="flex h-12 w-12 items-center justify-center rounded-xl bg-slate-50">{icon}</div>
        <div className="min-w-0">
          <p className="truncate text-sm font-black">{file?.name || "파일을 선택해주세요"}</p>
          <p className="mt-1 text-xs font-semibold text-slate-500">{file ? `${(file.size / 1024 / 1024).toFixed(1)}MB` : helper}</p>
        </div>
      </div>

      <label className="mt-4 flex cursor-pointer items-center justify-center gap-2 rounded-xl border border-slate-200 bg-white px-4 py-2 text-sm font-black text-slate-700 hover:bg-slate-50">
        <Upload className="h-4 w-4" />
        파일 선택
        <input
          type="file"
          accept={accept}
          className="hidden"
          onChange={(event) => {
            const selected = event.target.files?.[0];
            if (selected) onChange(selected);
            event.target.value = "";
          }}
        />
      </label>
    </div>
  );
}

function SelectField({ label, value, onChange, children }) {
  return (
    <label className="block">
      <span className="mb-1 block text-xs font-black text-slate-500">{label}</span>
      <select
        value={value}
        onChange={(event) => onChange(event.target.value)}
        className="h-11 w-full rounded-xl border border-slate-200 bg-white px-3 text-sm font-bold outline-none focus:border-blue-500"
      >
        {children}
      </select>
    </label>
  );
}

function TextInput({ label, value, onChange, placeholder = "" }) {
  return (
    <label className="block">
      <span className="mb-1 block text-xs font-black text-slate-500">{label}</span>
      <input
        value={value}
        placeholder={placeholder}
        onChange={(event) => onChange(event.target.value)}
        className="h-11 w-full rounded-xl border border-slate-200 px-3 text-sm font-bold outline-none focus:border-blue-500"
      />
    </label>
  );
}

function NumberInput({ label, value, onChange, min, max, step }) {
  return (
    <label className="block">
      <span className="mb-1 block text-xs font-black text-slate-500">{label}</span>
      <input
        type="number"
        min={min}
        max={max}
        step={step}
        value={value}
        onChange={(event) => onChange(Number(event.target.value))}
        className="h-11 w-full rounded-xl border border-slate-200 px-3 text-sm font-bold outline-none focus:border-blue-500"
      />
    </label>
  );
}

function CheckToggle({ label, checked, onChange }) {
  return (
    <label className="flex cursor-pointer items-center gap-2 rounded-xl border border-slate-200 bg-white px-3 py-2 text-sm font-bold text-slate-700">
      <input
        type="checkbox"
        checked={Boolean(checked)}
        onChange={(event) => onChange(event.target.checked)}
        className="h-4 w-4 accent-blue-600"
      />
      {label}
    </label>
  );
}

function InfoCard({ label, value }) {
  return (
    <div className="rounded-xl border border-slate-200 bg-slate-50 p-3">
      <p className="text-xs font-black text-slate-500">{label}</p>
      <p className="mt-1 truncate font-black text-slate-900">{value}</p>
    </div>
  );
}

function ActionCard({ title, desc, icon, buttonText, onClick, disabled, secondaryText, onSecondaryClick }) {
  return (
    <div className="rounded-2xl border border-slate-200 bg-white p-6">
      <div className="flex h-14 w-14 items-center justify-center rounded-2xl bg-slate-50">
        {icon}
      </div>
      <p className="mt-5 text-xl font-black">{title}</p>
      <p className="mt-3 min-h-[72px] text-sm font-semibold leading-6 text-slate-600">{desc}</p>
      <button
        type="button"
        onClick={onClick}
        disabled={disabled}
        className="mt-5 w-full rounded-xl bg-blue-600 px-4 py-3 font-black text-white hover:bg-blue-700 disabled:cursor-not-allowed disabled:bg-blue-300"
      >
        {buttonText}
      </button>
      {secondaryText ? (
        <button
          type="button"
          onClick={onSecondaryClick}
          className="mt-2 w-full rounded-xl border border-slate-200 bg-white px-4 py-3 font-black text-slate-700 hover:bg-slate-50"
        >
          {secondaryText}
        </button>
      ) : null}
    </div>
  );
}

function HighlightedText({ text, word }) {
  const regex = new RegExp(`(\\b${escapeRegex(word)}\\b)`, "gi");
  const parts = String(text || "").split(regex);

  return (
    <>
      {parts.map((part, index) => {
        const isMatch = normalizeEnglishWord(part) === normalizeEnglishWord(word);

        return isMatch ? (
          <mark key={`${part}-${index}`} className="rounded bg-yellow-200 px-1 font-black text-slate-900">
            {part}
          </mark>
        ) : (
          <React.Fragment key={`${part}-${index}`}>{part}</React.Fragment>
        );
      })}
    </>
  );
}

function PreviewBlock({ title, text, highlightWord }) {
  return (
    <div className="mt-6">
      <p className="mb-2 font-black text-blue-700">{title}</p>
      <div className="rounded-2xl border border-blue-100 bg-blue-50/40 p-4 text-base font-medium leading-8 text-slate-800">
        <HighlightedText text={text} word={highlightWord} />
      </div>
    </div>
  );
}

function QuestionPreview({ candidate }) {
  return (
    <div className="mt-6">
      <p className="mb-2 font-black text-blue-700">빈칸 문제로 변환 미리보기</p>
      <div className={cx("rounded-2xl border p-4", candidate.problemReady ? "border-slate-200 bg-white" : "border-red-200 bg-red-50")}>
        <p className="text-sm font-black text-slate-500">다음 글의 빈칸에 들어갈 말로 가장 적절한 것을 고르시오.</p>
        <p className="mt-4 text-lg font-semibold leading-8 text-slate-900">{candidate.blankQuestion || "빈칸 문제를 생성할 수 없습니다."}</p>
        <div className="mt-4 grid grid-cols-2 gap-2 border-t border-slate-200 pt-4">
          {(candidate.options || []).map((option, index) => (
            <p key={`${option}-${index}`} className="text-base font-bold text-slate-700">
              {toCircleNumber(index + 1)} {option}
            </p>
          ))}
        </div>
        <p className="mt-3 text-sm font-black text-green-700">
          정답: {toCircleNumber((candidate.answerIndex ?? 0) + 1)} {candidate.answerWord} / {candidate.answerMeaning}
        </p>
        {!candidate.problemReady ? (
          <p className="mt-2 text-sm font-bold text-red-600">문제화 불가: 직접 수정에서 빈칸/보기/정답을 확인해주세요.</p>
        ) : null}
      </div>
    </div>
  );
}

function PdfPagePreview({
  pageNo,
  imageUrl,
  loading,
  error,
  scale,
  highlightBoxes = [],
  pdfFileUrl = "",
  onZoomIn,
  onZoomOut,
}) {
  const safeScale = scale || 1;
  const [imageLooksBlank, setImageLooksBlank] = useState(false);

  useEffect(() => {
    setImageLooksBlank(false);
  }, [imageUrl, pageNo]);

  const browserPreviewSrc = pdfFileUrl
    ? `${pdfFileUrl}#page=${Math.max(1, Number(pageNo) || 1)}&zoom=${Math.round(safeScale * 100)}`
    : "";

  const handlePreviewImageLoad = (event) => {
    const image = event.currentTarget;

    try {
      const naturalWidth = image.naturalWidth || image.width || 0;
      const naturalHeight = image.naturalHeight || image.height || 0;

      if (!naturalWidth || !naturalHeight) {
        setImageLooksBlank(false);
        return;
      }

      const sampleWidth = Math.min(160, naturalWidth);
      const sampleHeight = Math.min(220, naturalHeight);
      const canvas = document.createElement("canvas");
      const context = canvas.getContext("2d", { willReadFrequently: true });

      if (!context) {
        setImageLooksBlank(false);
        return;
      }

      canvas.width = sampleWidth;
      canvas.height = sampleHeight;
      context.drawImage(image, 0, 0, sampleWidth, sampleHeight);

      const pixels = context.getImageData(0, 0, sampleWidth, sampleHeight).data;
      let sampled = 0;
      let nonWhite = 0;

      for (let index = 0; index < pixels.length; index += 4 * 6) {
        const red = pixels[index];
        const green = pixels[index + 1];
        const blue = pixels[index + 2];
        const alpha = pixels[index + 3];

        if (alpha < 10) continue;

        sampled += 1;

        if (!(red >= 245 && green >= 245 && blue >= 245)) {
          nonWhite += 1;
        }
      }

      const nonWhiteRatio = sampled ? nonWhite / sampled : 1;
      setImageLooksBlank(nonWhiteRatio < 0.003);
    } catch (loadError) {
      setImageLooksBlank(false);
    }
  };

  const validHighlightBoxes = (Array.isArray(highlightBoxes) ? highlightBoxes : [])
    .map((box, index) => {
      const viewportWidth = Number(box.viewportWidth) || 0;
      const viewportHeight = Number(box.viewportHeight) || 0;
      const rawX = Number(box.x);
      const rawY = Number(box.y);
      const rawWidth = Number(box.width);
      const rawHeight = Number(box.height);

      if (!viewportWidth || !viewportHeight) return null;
      if (![rawX, rawY, rawWidth, rawHeight].every(Number.isFinite)) return null;
      if (rawWidth <= 0 || rawHeight <= 0) return null;

      const left = rawX * safeScale;
      const topBase = box.source === "ocr"
        ? rawY
        : viewportHeight - rawY - rawHeight;
      const top = Math.max(0, topBase * safeScale);
      const width = rawWidth * safeScale;
      const height = rawHeight * safeScale;
      const pageWidth = viewportWidth * safeScale;
      const pageHeight = viewportHeight * safeScale;

      if (left < 0 || top < 0) return null;
      if (left + width > pageWidth + 4) return null;
      if (top + height > pageHeight + 4) return null;
      if (width > pageWidth * 0.4) return null;
      if (height > pageHeight * 0.1) return null;

      return {
        key: `${box.text || "highlight"}-${index}`,
        left,
        top,
        width: Math.max(8, width),
        height: Math.max(6, height),
      };
    })
    .filter(Boolean);

  const hasHighlights = validHighlightBoxes.length > 0;
  const shouldUseBrowserPreview = Boolean(imageLooksBlank && browserPreviewSrc);
  const shouldShowHighlights = Boolean(!shouldUseBrowserPreview && !imageLooksBlank && hasHighlights);

  return (
    <div className="mt-6">
      <div className="mb-2 flex items-center justify-between gap-3">
        <p className="font-black text-blue-700">PDF 원문 페이지 전체 미리보기</p>
        <div className="flex items-center gap-2">
          <span className="rounded-full bg-slate-100 px-2.5 py-1 text-xs font-black text-slate-600">
            p.{pageNo || "-"} · {Math.round(safeScale * 100)}%
          </span>
          <button
            type="button"
            onClick={onZoomOut}
            className="rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs font-black text-slate-700 hover:bg-slate-50"
          >
            축소
          </button>
          <button
            type="button"
            onClick={onZoomIn}
            className="rounded-lg border border-slate-200 bg-white px-2 py-1 text-xs font-black text-slate-700 hover:bg-slate-50"
          >
            확대
          </button>
        </div>
      </div>

      <div className="max-h-[720px] overflow-auto rounded-2xl border border-slate-200 bg-slate-100 p-3">
        {loading ? (
          <div className="flex min-h-[360px] items-center justify-center gap-2 text-sm font-black text-slate-500">
            <Loader2 className="h-5 w-5 animate-spin" />
            PDF 페이지 이미지를 불러오는 중입니다.
          </div>
        ) : error ? (
          <div className="flex min-h-[240px] items-center justify-center rounded-xl border border-red-100 bg-red-50 p-6 text-center text-sm font-bold text-red-600">
            {error}
          </div>
        ) : imageUrl ? (
          shouldUseBrowserPreview ? (
            <div className="mx-auto w-fit">
              <div className="mb-2 rounded-xl border border-amber-100 bg-amber-50 px-3 py-2 text-xs font-black text-amber-700">
                페이지 이미지가 거의 빈 화면으로 렌더링되어 하이라이트를 숨기고 PDF 원문 페이지를 직접 표시합니다.
              </div>
              <iframe
                title={`PDF ${pageNo}페이지 원문 미리보기`}
                src={browserPreviewSrc}
                className="h-[680px] w-[920px] rounded-xl border border-slate-200 bg-white shadow"
              />
            </div>
          ) : (
            <div className="relative mx-auto w-fit">
              <img
                src={imageUrl}
                alt={`PDF ${pageNo}페이지 원문 미리보기`}
                className="block max-w-none rounded-xl bg-white shadow"
                onLoad={handlePreviewImageLoad}
              />
              {shouldShowHighlights ? (
                <div className="pointer-events-none absolute inset-0">
                  {validHighlightBoxes.map((box) => (
                    <div
                      key={box.key}
                      className="absolute rounded bg-yellow-300/55 ring-2 ring-yellow-400/70"
                      style={{
                        left: box.left,
                        top: box.top,
                        width: box.width,
                        height: box.height,
                      }}
                    />
                  ))}
                </div>
              ) : null}
            </div>
          )
        ) : (
          <div className="flex min-h-[240px] items-center justify-center rounded-xl border border-dashed border-slate-300 bg-white text-sm font-bold text-slate-500">
            후보를 선택하면 해당 PDF 페이지 전체가 이미지로 표시됩니다.
          </div>
        )}
      </div>
    </div>
  );
}
function EditCandidateModal({ candidate, setCandidate, onClose, onApply }) {
  const updateOption = (index, value) => {
    const next = [...(candidate.options || [])];
    next[index] = value;
    setCandidate({ ...candidate, options: next });
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/40 p-6">
      <div className="max-h-[90vh] w-full max-w-4xl overflow-auto rounded-3xl bg-white p-6 shadow-2xl">
        <div className="mb-5 flex items-center justify-between">
          <div>
            <p className="text-2xl font-black">직접 수정</p>
            <p className="mt-1 text-sm font-semibold text-slate-500">{candidate.word} / {candidate.meaning}</p>
          </div>
          <button type="button" onClick={onClose} className="rounded-xl p-2 hover:bg-slate-100">
            <X className="h-6 w-6" />
          </button>
        </div>

        <label className="mb-4 block">
          <span className="mb-1 block text-sm font-black">원문 문맥</span>
          <textarea
            value={candidate.contextText || ""}
            onChange={(event) => setCandidate({ ...candidate, contextText: event.target.value })}
            rows={5}
            className="w-full rounded-xl border border-slate-200 p-3 text-sm font-medium leading-6 outline-none focus:border-blue-500"
          />
        </label>

        <label className="mb-4 block">
          <span className="mb-1 block text-sm font-black">해석</span>
          <textarea
            value={candidate.translation || ""}
            onChange={(event) => setCandidate({ ...candidate, translation: event.target.value })}
            rows={3}
            className="w-full rounded-xl border border-slate-200 p-3 text-sm font-medium leading-6 outline-none focus:border-blue-500"
          />
        </label>

        <label className="mb-4 block">
          <span className="mb-1 block text-sm font-black">빈칸 문맥</span>
          <textarea
            value={candidate.blankContext || ""}
            onChange={(event) => setCandidate({ ...candidate, blankContext: event.target.value })}
            rows={5}
            className="w-full rounded-xl border border-slate-200 p-3 text-sm font-medium leading-6 outline-none focus:border-blue-500"
          />
        </label>

        <label className="mb-4 block">
          <span className="mb-1 block text-sm font-black">빈칸 문제 문장</span>
          <textarea
            value={candidate.blankQuestion || ""}
            onChange={(event) => setCandidate({ ...candidate, blankQuestion: event.target.value })}
            rows={3}
            className="w-full rounded-xl border border-slate-200 p-3 text-sm font-medium leading-6 outline-none focus:border-blue-500"
          />
        </label>

        <div className="mb-4 grid grid-cols-2 gap-3">
          {[0, 1, 2, 3].map((index) => (
            <label key={index} className="block">
              <span className="mb-1 block text-sm font-black">보기 {toCircleNumber(index + 1)}</span>
              <input
                value={candidate.options?.[index] || ""}
                onChange={(event) => updateOption(index, event.target.value)}
                className="h-11 w-full rounded-xl border border-slate-200 px-3 text-sm font-bold outline-none focus:border-blue-500"
              />
            </label>
          ))}
        </div>

        <div className="mb-4 grid grid-cols-2 gap-3">
          <SelectField
            label="정답 번호"
            value={String(candidate.answerIndex ?? 0)}
            onChange={(value) => setCandidate({ ...candidate, answerIndex: Number(value) })}
          >
            <option value="0">①</option>
            <option value="1">②</option>
            <option value="2">③</option>
            <option value="3">④</option>
          </SelectField>

          <label className="block">
            <span className="mb-1 block text-xs font-black text-slate-500">메모</span>
            <input
              value={candidate.memo || ""}
              onChange={(event) => setCandidate({ ...candidate, memo: event.target.value })}
              className="h-11 w-full rounded-xl border border-slate-200 px-3 text-sm font-bold outline-none focus:border-blue-500"
            />
          </label>
        </div>

        <div className="flex justify-end gap-3">
          <button type="button" onClick={onClose} className="rounded-xl border border-slate-200 bg-white px-5 py-3 font-black text-slate-700">
            취소
          </button>
          <button type="button" onClick={onApply} className="rounded-xl bg-blue-600 px-5 py-3 font-black text-white">
            수정 적용
          </button>
        </div>
      </div>
    </div>
  );
}
