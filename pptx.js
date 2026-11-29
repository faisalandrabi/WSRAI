const fs = require('fs');
const path = require('path');
const { Automizer, modify } = require('pptx-automizer');
const { config } = require('./config');

function getWeekDateString(date = new Date()) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function getNewestPptxInDir(wsrDir) {
  if (!fs.existsSync(wsrDir)) {
    throw new Error(`WSR directory does not exist: ${wsrDir}`);
  }

  const entries = fs.readdirSync(wsrDir, { withFileTypes: true });
  const pptxFiles = entries
    .filter(
      (entry) =>
        entry.isFile() &&
        entry.name.toLowerCase().endsWith('.pptx') &&
        !entry.name.startsWith('~$')
    )
    .map((entry) => {
      const fullPath = path.join(wsrDir, entry.name);
      const stat = fs.statSync(fullPath);
      return {
        name: entry.name,
        fullPath,
        mtimeMs: stat.mtimeMs,
      };
    });

  if (pptxFiles.length === 0) {
    throw new Error(`No .pptx files found in WSR directory: ${wsrDir}`);
  }

  pptxFiles.sort((a, b) => {
    if (b.mtimeMs !== a.mtimeMs) return b.mtimeMs - a.mtimeMs;
    return b.name.localeCompare(a.name);
  });

  return pptxFiles[0].fullPath;
}

function getNextVersionPath(pptxPath) {
  const dir = path.dirname(pptxPath);
  const ext = path.extname(pptxPath);
  const base = path.basename(pptxPath, ext);
  const match = base.match(/^(.*)_v(\d+)$/i);
  const stem = match ? match[1] : base;
  let version = match ? Number.parseInt(match[2], 10) + 1 : 2;

  let candidate = path.join(dir, `${stem}_v${version}${ext}`);
  while (fs.existsSync(candidate)) {
    version += 1;
    candidate = path.join(dir, `${stem}_v${version}${ext}`);
  }
  return candidate;
}

function copyLatestWsr(wsrDir = config.paths.wsrDir, weekDate = getWeekDateString()) {
  const latestPath = getNewestPptxInDir(wsrDir);
  let version = 1;
  let destPath = path.join(wsrDir, `WSR_${weekDate}_v${version}.pptx`);
  while (fs.existsSync(destPath)) {
    version += 1;
    destPath = path.join(wsrDir, `WSR_${weekDate}_v${version}.pptx`);
  }

  fs.copyFileSync(latestPath, destPath);
  return {
    sourcePath: latestPath,
    copiedPath: destPath,
    weekDate,
  };
}

async function extractSlideText(pptxPath) {
  if (!fs.existsSync(pptxPath)) {
    throw new Error(`PPTX file not found: ${pptxPath}`);
  }

  const dir = path.dirname(pptxPath);
  const filename = path.basename(pptxPath);

  const automizer = new Automizer({
    templateDir: dir,
    outputDir: dir,
    verbosity: 0,
  });

  const pres = automizer.loadRoot(filename).load(filename, 'source');
  const info = await pres.getInfo();
  const slides = info.slidesByTemplate('source');

  return slides.map((slide, idx) => {
    const elements = (slide.elements || [])
      .filter((el) => el.hasTextBody)
      .map((el) => {
        const rawLines = typeof el.getText === 'function' ? el.getText() : [];
        const text = Array.isArray(rawLines) ? rawLines.join('\n') : String(rawLines || '');
        return {
          name: el.name,
          id: el.id,
          text,
        };
      })
      .filter((el) => el.text.trim().length > 0);

    return {
      slideNumber: idx + 1,
      sourceSlideNumber: slide.number,
      elements,
    };
  });
}

function replaceTextInElementXml(elementXml, findText, replaceText) {
  if (!findText) {
    const lines = String(replaceText ?? '').split(/\r?\n/);
    if (lines.length <= 1) {
      modify.setText(lines[0] || '')(elementXml);
    } else {
      modify.setMultiText(
        lines.map((line) => ({
          paragraph: {},
          textRuns: [{ text: line }],
        }))
      )(elementXml);
    }
    return true;
  }

  const paragraphs = elementXml.getElementsByTagName('a:p');
  let replaced = false;

  for (let pIdx = 0; pIdx < paragraphs.length; pIdx += 1) {
    const pNode = paragraphs.item(pIdx);
    const tNodes = pNode.getElementsByTagName('a:t');
    if (!tNodes || tNodes.length === 0) continue;

    // First check individual <a:t> nodes to preserve per-run styling whenever possible.
    let singleNodeMatched = false;
    for (let tIdx = 0; tIdx < tNodes.length; tIdx += 1) {
      const tNode = tNodes.item(tIdx);
      const current = tNode.textContent || '';
      if (current.includes(findText)) {
        tNode.textContent = current.split(findText).join(replaceText);
        singleNodeMatched = true;
        replaced = true;
      }
    }

    if (singleNodeMatched) continue;

    // Fallback: the search string spans multiple <a:t> runs in the same paragraph.
    let combined = '';
    for (let tIdx = 0; tIdx < tNodes.length; tIdx += 1) {
      combined += tNodes.item(tIdx).textContent || '';
    }
    if (combined.includes(findText)) {
      const updated = combined.split(findText).join(replaceText);
      tNodes.item(0).textContent = updated;
      for (let tIdx = 1; tIdx < tNodes.length; tIdx += 1) {
        tNodes.item(tIdx).textContent = '';
      }
      replaced = true;
    }
  }

  // Fallback across the whole shape if findText spans multiple paragraphs.
  if (!replaced) {
    const allT = elementXml.getElementsByTagName('a:t');
    const allLines = [];
    for (let pIdx = 0; pIdx < paragraphs.length; pIdx += 1) {
      const tNodes = paragraphs.item(pIdx).getElementsByTagName('a:t');
      let line = '';
      for (let tIdx = 0; tIdx < tNodes.length; tIdx += 1) {
        line += tNodes.item(tIdx).textContent || '';
      }
      allLines.push(line);
    }
    const fullText = allLines.join('\n');
    if (fullText.includes(findText) && allT.length > 0) {
      const updatedFull = fullText.split(findText).join(replaceText);
      const lines = updatedFull.split(/\r?\n/);
      if (lines.length <= 1) {
        modify.setText(lines[0] || '')(elementXml);
      } else {
        modify.setMultiText(
          lines.map((line) => ({
            paragraph: {},
            textRuns: [{ text: line }],
          }))
        )(elementXml);
      }
      replaced = true;
    }
  }

  return replaced;
}

function findMatchingElements(slideElements, change) {
  const textElements = (slideElements || []).filter((el) => el.hasTextBody);

  if (change.element) {
    const exact = textElements.filter(
      (el) => el.name === change.element || el.id === String(change.element)
    );
    if (exact.length > 0) return exact;

    const targetLower = String(change.element).toLowerCase();
    const caseInsensitive = textElements.filter(
      (el) => (el.name || '').toLowerCase() === targetLower
    );
    if (caseInsensitive.length > 0) return caseInsensitive;
  }

  if (change.find) {
    const byText = textElements.filter((el) => {
      const lines = typeof el.getText === 'function' ? el.getText() : [];
      const text = Array.isArray(lines) ? lines.join('\n') : String(lines || '');
      return text.includes(change.find);
    });
    if (byText.length > 0) return byText;
  }

  return [];
}

async function applyChanges(pptxPath, changes) {
  if (!fs.existsSync(pptxPath)) {
    throw new Error(`PPTX file not found: ${pptxPath}`);
  }
  if (!Array.isArray(changes) || changes.length === 0) {
    throw new Error('changes must be a non-empty array');
  }

  const dir = path.dirname(pptxPath);
  const inputFilename = path.basename(pptxPath);
  const outputPath = getNextVersionPath(pptxPath);
  const outputFilename = path.basename(outputPath);

  const automizer = new Automizer({
    templateDir: dir,
    outputDir: dir,
    removeExistingSlides: true,
    verbosity: 0,
  });

  const pres = automizer.loadRoot(inputFilename).load(inputFilename, 'source');
  const info = await pres.getInfo();
  const slides = info.slidesByTemplate('source');

  let appliedCount = 0;
  const details = [];

  slides.forEach((slideInfo, idx) => {
    const oneBasedSlide = idx + 1;
    const slideChanges = changes.filter(
      (c) =>
        c.slide === undefined ||
        c.slide === null ||
        Number(c.slide) === oneBasedSlide ||
        Number(c.slide) === slideInfo.number
    );

    pres.addSlide('source', slideInfo.number, (slide) => {
      for (const change of slideChanges) {
        const targets = findMatchingElements(slideInfo.elements, change);
        for (const target of targets) {
          slide.modifyElement(target.name, [
            (elementXml) => {
              const didReplace = replaceTextInElementXml(
                elementXml,
                change.find || '',
                change.replace ?? ''
              );
              if (didReplace) {
                appliedCount += 1;
                details.push({
                  slide: oneBasedSlide,
                  element: target.name,
                  find: change.find || null,
                  replace: change.replace ?? '',
                });
              }
            },
          ]);
        }
      }
    });
  });

  await pres.write(outputFilename);

  return {
    outputPath,
    appliedCount,
    details,
  };
}

module.exports = {
  getWeekDateString,
  getNewestPptxInDir,
  getNextVersionPath,
  copyLatestWsr,
  extractSlideText,
  applyChanges,
};

