function extractXmlParagraphs(xmlString) {
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlString, "application/xml");
  const paragraphs = xmlDoc.getElementsByTagName("a:p");
  const lines = [];

  for (let i = 0; i < paragraphs.length; i++) {
    const textNodes = paragraphs[i].getElementsByTagName("a:t");
    let line = "";
    for (let j = 0; j < textNodes.length; j++) {
      line += textNodes[j].textContent || "";
    }
    if (line.trim()) {
      lines.push(line.trim());
    }
  }

  return lines;
}

export async function parsePptx(file) {
  const buffer = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buffer);

  const slidePaths = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const numA = parseInt(a.match(/slide(\d+)\.xml/i)[1], 10);
      const numB = parseInt(b.match(/slide(\d+)\.xml/i)[1], 10);
      return numA - numB;
    });

  const sections = [];

  for (let i = 0; i < slidePaths.length; i++) {
    const slideNum = i + 1;
    const slideXml = await zip.files[slidePaths[i]].async("string");
    const lines = extractXmlParagraphs(slideXml);

    // Cek juga jika ada catatan pembicara (Speaker Notes) di slide ini
    const notePath = `ppt/notesSlides/notesSlide${slideNum}.xml`;
    if (zip.files[notePath]) {
      const noteXml = await zip.files[notePath].async("string");
      const noteLines = extractXmlParagraphs(noteXml).filter((t) => !/^\d+$/.test(t));
      if (noteLines.length > 0) {
        lines.push(`[Catatan Pembicara] ${noteLines.join(" ")}`);
      }
    }

    sections.push({
      title: `Slide ${slideNum}`,
      lines
    });
  }

  return {
    kind: "sections",
    fileName: file.name,
    formatLabel: "PowerPoint (.pptx)",
    sections
  };
}