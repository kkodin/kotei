"use strict";

const REPORT_WORK_LINE_WIDTH = 36;

function fitReportWork(text, caret = text.length) {
  const chars = typeof Intl.Segmenter === "function"
    ? Array.from(new Intl.Segmenter("ja", { granularity: "grapheme" }).segment(text), item => item.segment)
    : Array.from(text);
  let output = "", width = 0, offset = 0, selection = 0;
  for (const char of chars) {
    const units = /^[\x20-\x7e\uff61-\uff9f]$/u.test(char) ? 1 : 2;
    if (char === "\n") width = 0;
    else {
      if (width + units > REPORT_WORK_LINE_WIDTH) {
        output += "\n";
        width = 0;
      }
      width += units;
    }
    output += char;
    offset += char.length;
    if (offset <= caret) selection = output.length;
  }
  return { text: output, caret: selection };
}
