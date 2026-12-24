// Adds lines as new paragraphs at the end of a Word document's XML
function addParagraphs(xml, lines) {
  const esc = s => s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "")
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  const added = lines.map(l => `<w:p><w:r><w:t xml:space="preserve">${esc(l)}</w:t></w:r></w:p>`).join("");
  // Word keeps page settings last, so new text goes just before them
  const end = /(<w:sectPr\b(?:(?!<\/w:p>)[\s\S])*)?<\/w:body>/;
  if (!end.test(xml)) throw new Error("Unrecognised Word file");
  return xml.replace(end, match => added + match);
}
