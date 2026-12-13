'use strict';

const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

async function buildSampleDocx() {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
  );
  zip.folder('_rels').file(
    '.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );
  zip.folder('word').file(
    'document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Safety policy</w:t></w:r></w:p>
    <w:p><w:r><w:t>All staff must wear PPE in the workshop.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Visitors sign in at reception before entry.</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Incident reporting</w:t></w:r></w:p>
    <w:p><w:r><w:t>Report near misses within 24 hours to the shift lead.</w:t></w:r></w:p>
  </w:body>
</w:document>`
  );
  return Buffer.from(await zip.generateAsync({ type: 'nodebuffer' }));
}

async function main() {
  const out = path.join(__dirname, '..', 'sample', 'sample-review.docx');
  fs.writeFileSync(out, await buildSampleDocx());
  console.log('Wrote', out);
}

if (require.main === module) {
  main().catch((err) => {
    console.error(err);
    process.exit(1);
  });
}

module.exports = { buildSampleDocx };
