// ---------------------------------------------------------------------------
// txt_types.h - the flowing text selection's value types, shared by two
// compilers: common.h (the app, after the Win32 headers) and
// scripts/text_check.cpp (the Linux harness, which compiles the pure
// selection core out of pdf_render.inl against these same structs - no
// Windows headers may appear here).
// ---------------------------------------------------------------------------
#ifndef DOCSY_TXT_TYPES_H
#define DOCSY_TXT_TYPES_H

#include <vector>
#include <string>

// ---- flowing text selection (port of KillerPDF's TextRunService + #127) ----
// A page's selectable units - the PDF text layer's own letters, read by the
// KillerPDF-engine port in pdf_text.inl (all languages the file carries:
// ToUnicode CMaps, standard encodings, Identity-H composites), with the OS
// OCR's per-word boxes as the fallback for scanned pages - are grouped into
// visual lines by vertical band overlap, read in column-aware order, and a
// drag tracks the run of units between two carets (page, index) in that
// reading order. Geometry lives in page-DIP space with the top-left origin
// the render uses, so painting is the same scale the page bitmap already
// uses. Empty page areas are dead to the mouse - the wheel and the keys own
// scrolling, so a grab on the page always means selection, never a scroll.
struct TxtCell {                      // one selectable unit: a character sliced out
    std::wstring text;                // of the text layer's letters (pdf_text.inl) or,
                                      // on scanned pages, of an OCR word box
                                      // (TtSplitChars cuts word boxes into
                                      // KillerPDF's letter-granular cells)
    float l = 0, r = 0, t = 0, b = 0;
    int word = 0, line = 0;           // the word ordinal (renumbered in reading
                                      // order by TtLines) and the line's index
};
struct TxtLine {                      // a contiguous slice of the flattened cells
    int start = 0, count = 0;
    float top = 0, bottom = 0, left = 0, right = 0;
    bool rtl = false;                 // the line reads right-to-left (KillerPDF's
                                      // RunLine.RightToLeft): its words and letters
                                      // stream right-to-left in logical order, so
                                      // carets clamp mirrored
    int end() const { return start + count; }
};
struct TxtPage {
    float w = 0, h = 0;               // page size in DIPs
    unsigned long long tick = 0;      // LRU stamp
    bool parked = false;              // a pump's placeholder, not a build: the AI
                                      // index and the summary extraction park empty
                                      // entries here to mark "OCR in flight" - TtFor
                                      // must rebuild a parked page on touch instead
                                      // of serving the empty shell as the page's
                                      // final truth (selection went dead mid-session
                                      // when a pump crossed the page first)
    std::vector<TxtCell> cells;
    std::vector<TxtLine> lines;
};
struct FRect { float x, y, w, h; };   // selection quad in page DIPs

// ---- the soup gate (pure: the app's pumps and scripts/pdf_text_check.cpp) ----
// The engine text layer's failure is SILENT: a font whose ToUnicode map is
// missing or lying still decodes - the extractor falls back to the font's
// own encoding, and the bytes of Arabic glyphs arrive as CP1252: accented
// Latin, bullets, dots ("e.uÀ•è", "I-E-•-•.IA"). Every character is a valid
// letter or mark, so the U+FFFD counter stays at zero and the soup rides
// into the summary word for word. The gate the extractor cannot run, the
// reader runs:
//   1. marks against letters - real prose (Arabic above all, whose commas
//      and periods are sparse) stays far under a third; the soup's dots and
//      bullets are half the page;
//   2. accented high-Latin domination - Arabic glyph bytes read through
//      CP1252 land in 0xC0-0x24F; real Latin prose is ASCII at its core;
//   3. the ask's own script - an Arabic summary whose page names almost no
//      Arabic letter is soup when the document itself vouches Arabic (some
//      pages extracted real Arabic) or the marks corroborate. A page whose
//      Latin looks real under an Arabic ask is decided later by the OCR
//      road's own score (see AiOcrArrive): the flight must read the ask's
//      script BETTER than the soup did, so a genuine Latin page keeps its
//      letters and a missing OCR pack keeps the soup rather than nothing.
static inline int TxtScriptPermille(const std::wstring& t, const std::string& lang) {
    int letters = 0, ins = 0;
    for (wchar_t ch : t) {
        bool letter = false, hit = false;
        if ((ch >= L'a' && ch <= L'z') || (ch >= L'A' && ch <= L'Z')) letter = true;
        else if (ch >= 0xC0 && ch <= 0x24F) letter = true;
        else if (ch >= 0x1E00 && ch <= 0x1EFF) letter = true;
        else if ((ch >= 0x600 && ch <= 0x6FF) || (ch >= 0x750 && ch <= 0x77F)
                 || (ch >= 0xFB50 && ch <= 0xFDFF) || (ch >= 0xFE70 && ch <= 0xFEFF)) {
            letter = true; hit = (lang == "Arabic");
        } else if (ch >= 0x400 && ch <= 0x4FF) {
            letter = true; hit = (lang == "Russian");
        } else if ((ch >= 0x4E00 && ch <= 0x9FFF) || (ch >= 0x3400 && ch <= 0x4DBF)) {
            letter = true; hit = (lang == "Chinese" || lang == "Japanese");
        } else if (ch >= 0x3040 && ch <= 0x30FF) {
            letter = true; hit = (lang == "Japanese");
        }
        if (letter) { letters++; if (hit) ins++; }
    }
    // -1: the ask names no script the text could carry (the Latin family -
    // the soup itself is Latin) - the caller decides by its own lights
    return letters ? ins * 1000 / letters : -1;
}
static inline bool TxtSoupIs(const TxtPage& pt, const std::string& lang,
                             bool docShownArabic) {
    int letters = 0, marks = 0, high = 0, arabic = 0;
    for (const TxtCell& c : pt.cells) {
        for (wchar_t ch : c.text) {
            bool letter = false;
            if ((ch >= L'a' && ch <= L'z') || (ch >= L'A' && ch <= L'Z')) letter = true;
            else if ((ch >= 0xC0 && ch <= 0x24F) || (ch >= 0x1E00 && ch <= 0x1EFF)) {
                letter = true; high++;
            } else if ((ch >= 0x600 && ch <= 0x6FF) || (ch >= 0x750 && ch <= 0x77F)
                       || (ch >= 0xFB50 && ch <= 0xFDFF) || (ch >= 0xFE70 && ch <= 0xFEFF)) {
                letter = true; arabic++;
            } else if ((ch >= 0x400 && ch <= 0x4FF) || (ch >= 0x4E00 && ch <= 0x9FFF)
                       || (ch >= 0x3400 && ch <= 0x4DBF) || (ch >= 0x3040 && ch <= 0x30FF)) {
                letter = true;
            }
            if (letter) letters++;
            else if (ch == L'.' || ch == L',' || ch == L'\'' || ch == L'"' || ch == L'-'
                     || ch == 0x2022 || ch == 0xB7 || ch == 0x2026
                     || ch == 0x201A || ch == 0x201E) marks++;
        }
    }
    if (letters < 24) return false;   // too small a sample to judge a page by
    if (marks * 10 > letters * 3) return true;       // >30% marks against letters
    if (high * 10 > letters * 7) return true;        // >70% accented high-Latin
    if (lang == "Arabic" && arabic * 20 < letters    // <5% Arabic under an Arabic ask
        && (docShownArabic || marks * 5 > letters))  // the document vouches, or the marks do
        return true;
    return false;
}
static inline std::wstring TxtCellsText(const std::vector<TxtCell>& cells) {
    std::wstring out;
    for (const TxtCell& c : cells) { out += c.text; out += L' '; }
    return out;
}

#endif // DOCSY_TXT_TYPES_H
