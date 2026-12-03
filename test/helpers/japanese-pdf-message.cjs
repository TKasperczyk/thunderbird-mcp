"use strict";

const JAPANESE_PDF_NAME = "見積書.pdf";
// ISO-2022-JP bytes include both the shift to JIS X 0208 and back to ASCII.
const JAPANESE_PDF_NAME_WORD = "=?iso-2022-jp?B?GyRCOCtAUT1xGyhCLnBkZg==?=";
const JAPANESE_PDF_BODY = "Please see the attached PDF.";

function japanesePdfMessage({ fallback = false, filename = JAPANESE_PDF_NAME_WORD, textParameter = "" } = {}) {
  const boundary = fallback ? "ordinary boundary" : "----=_NextPart_2026";
  const delimiter = `--${boundary}`;
  const name = `"${filename}"`;
  return [
    "MIME-Version: 1.0", "Content-Type: multipart/mixed;", `\tboundary="${boundary}"`, "",
    delimiter, `Content-Type: text/plain${textParameter}`, "Content-Transfer-Encoding: 7bit", "", JAPANESE_PDF_BODY,
    delimiter, "Content-Type: application/pdf;", `\tname=${name}`,
    "Content-Transfer-Encoding: base64", "Content-Disposition: attachment;", `\tfilename=${name}`,
    "", "JVBERi0xLjQK", `${delimiter}--`, "",
  ].join("\r\n");
}

module.exports = { JAPANESE_PDF_NAME, JAPANESE_PDF_NAME_WORD, JAPANESE_PDF_BODY, japanesePdfMessage };
