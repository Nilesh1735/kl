// Finds a one-time code in email text (subject, preview or body).
//
// Each number that could be a code gets a score: six digits score highest,
// and words like "code", "OTP" or "verification" nearby add more. Numbers
// that look like times, prices, dates, phone numbers, years or parts of a
// link are skipped. The highest score wins if it clears MIN_SCORE.

const KEYWORD_RE =
  /(?:\b(?:codes?|otp|passcode|pin|verification|verify|security|one[-\s]?time|2fa|mfa|log[-\s]?in|sign[-\s]?in|token|confirm(?:ation)?|authenticat(?:e|ion)|código|codigo|codice|kod|kode)\b|验证码|驗證碼|認証コード|인증)/i;

// "code: 123456", "your code is 123456", "OTP - 123456"
const DIRECT_PREFIX_RE =
  /(?:code|otp|passcode|pin|código|codigo|codice|kod|kode)\b(?:\s+is)?[\s:：=-]*$/i;

// Four to eight digits, or "123 456" / "123-456", optionally after a short
// letter prefix such as Google's "G-123456".
const CANDIDATE_RE =
  /(?<![\p{L}\p{N}_])(?:[A-Z]{1,3}-)?(\d{3}[ -]\d{3}|\d{4,8})(?![\p{L}\p{N}_])/gu;

// Letters-and-digits codes, only when they directly follow "code" or "OTP".
const ALNUM_RE =
  /(?:code|otp|passcode|pin)\b(?:\s+is)?[\s:：=-]*([A-Z0-9]{5,10})(?![\p{L}\p{N}])/giu;

const MIN_SCORE = 3.5;

function looksLikeOtherNumber(text, start, end) {
  const p1 = text[start - 1] ?? "";
  const p2 = text[start - 2] ?? "";
  const n1 = text[end] ?? "";
  const n2 = text[end + 1] ?? "";

  // $1234, € 1234
  if (/[$€£₹¥]/.test(p1) || (p1 === " " && /[$€£₹¥]/.test(p2))) return true;
  // +1234 (phone), #1234 (order number), 50%
  if (p1 === "+" || p1 === "#" || n1 === "%") return true;
  // 10:3045, 1.2345, 12/2026, 425-5550 and the same on the right side
  if (/[:.,/-]/.test(p1) && /\d/.test(p2)) return true;
  if (/[:.,/-]/.test(n1) && /\d/.test(n2)) return true;

  // Part of a link or an email address
  const left = text.slice(0, start).split(/\s/).pop() ?? "";
  const right = text.slice(end).split(/\s/)[0] ?? "";
  if (/[/@?=&]|www\.|https?:/i.test(left + right)) return true;

  return false;
}

function standsOnItsOwnLine(text, start, end) {
  const lineStart = text.lastIndexOf("\n", start - 1) + 1;
  const newline = text.indexOf("\n", end);
  const lineEnd = newline === -1 ? text.length : newline;
  return (
    text.slice(lineStart, start).trim() === "" &&
    text.slice(end, lineEnd).trim() === ""
  );
}

/**
 * @param {string} text
 * @returns {{ code: string, score: number } | null}
 */
export function extractOtp(text) {
  if (!text) return null;
  const source = String(text).replace(/ /g, " ");
  let best = null;

  const consider = (code, score, index) => {
    if (score < MIN_SCORE) return;
    if (!best || score > best.score) best = { code, score, index };
  };

  for (const match of source.matchAll(CANDIDATE_RE)) {
    const start = match.index;
    const end = start + match[0].length;
    const digits = match[1].replace(/\D/g, "");
    if (looksLikeOtherNumber(source, start, end)) continue;

    const before = source.slice(Math.max(0, start - 60), start);
    const after = source.slice(end, end + 40);
    const direct = DIRECT_PREFIX_RE.test(before);

    // A bare year (2026) is almost never the code unless it follows "code".
    if (/^(?:19|20)\d{2}$/.test(digits) && !direct) continue;
    // "123 456" is too easy to mistake for two separate numbers otherwise.
    if (/\D/.test(match[1]) && !direct && !KEYWORD_RE.test(before)) continue;

    let score = digits.length === 6 ? 3 : digits.length % 4 === 0 ? 1.5 : 1;
    if (direct) score += 5;
    else if (KEYWORD_RE.test(before)) score += 3.5;
    if (KEYWORD_RE.test(after)) score += 2;
    if (standsOnItsOwnLine(source, start, end)) score += 1.5;

    consider(digits, score, start);
  }

  for (const match of source.matchAll(ALNUM_RE)) {
    const code = match[1];
    const isMixed =
      code === code.toUpperCase() && /\d/.test(code) && /[A-Z]/.test(code);
    if (isMixed) consider(code, 7, match.index);
  }

  return best ? { code: best.code, score: best.score } : null;
}
