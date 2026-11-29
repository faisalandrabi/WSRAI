const fs = require('fs');
const path = require('path');
const PptxGenJS = require('pptxgenjs');

async function createSampleWsr(outputPath = path.resolve(__dirname, '..', 'wsr', 'WSR_sample.pptx')) {
  fs.mkdirSync(path.dirname(outputPath), { recursive: true });

  const pptx = new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE';

  const slide1 = pptx.addSlide();
  slide1.addText('Weekly Status Report (WSR)', {
    x: 0.6,
    y: 0.5,
    w: 11.5,
    h: 0.8,
    fontSize: 28,
    bold: true,
    objectName: 'HeaderTitle',
  });
  slide1.addText('Overall Status: Green | Sprint 14 Progress: 80% complete', {
    x: 0.6,
    y: 1.6,
    w: 11.5,
    h: 0.8,
    fontSize: 18,
    objectName: 'ExecutiveSummary',
  });
  slide1.addText('Key Highlight: Completed API integration and staging deployment.', {
    x: 0.6,
    y: 2.6,
    w: 11.5,
    h: 1.2,
    fontSize: 16,
    objectName: 'KeyHighlights',
  });

  const slide2 = pptx.addSlide();
  slide2.addText('Risks & Next Steps', {
    x: 0.6,
    y: 0.5,
    w: 11.5,
    h: 0.8,
    fontSize: 24,
    bold: true,
    objectName: 'Slide2Title',
  });
  slide2.addText('Risk: QA sign-off pending on payment module.', {
    x: 0.6,
    y: 1.6,
    w: 11.5,
    h: 1.0,
    fontSize: 16,
    objectName: 'RisksBox',
  });
  slide2.addText('Next Week: Begin production rollout and monitor telemetry.', {
    x: 0.6,
    y: 2.8,
    w: 11.5,
    h: 1.0,
    fontSize: 16,
    objectName: 'NextStepsBox',
  });

  await pptx.writeFile({ fileName: outputPath });
  return outputPath;
}

if (require.main === module) {
  createSampleWsr()
    .then((file) => console.log(`Sample WSR created at: ${file}`))
    .catch((err) => {
      console.error(err);
      process.exit(1);
    });
}

module.exports = { createSampleWsr };

