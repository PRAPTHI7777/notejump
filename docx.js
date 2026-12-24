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

// Builds the parts of a blank Word document, used when the chosen file is empty
function blankDocx(zip) {
  const x = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  const pkg = "http://schemas.openxmlformats.org/package/2006/";
  zip.file("[Content_Types].xml", `${x}<Types xmlns="${pkg}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
  zip.file("_rels/.rels", `${x}<Relationships xmlns="${pkg}relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/document.xml", `${x}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body></w:body></w:document>`);
}
