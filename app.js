const Exceljs = require('exceljs')
const LastFM = require('last-fm')
const lastfm = new LastFM('LASTFM-API-KEY', { userAgent: 'Calling-RecordCovers/1.0.0' })
const fs = require('fs');
const { Document, Packer, Paragraph, Table, TableRow, TableCell, WidthType, ImageRun, AlignmentType, TextRun } = require('docx');

// Delay function to avoid issues or denegations
function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

async function getTrackImage(artist, record) {
  // API Calling for General album search 
  async function searchImage(query) {
    return new Promise((resolve) => {
      lastfm.albumSearch({ q: query }, async (err, data) => {
        if (err || !data?.result?.[0]?.images?.length) return resolve(null);
        const images = data.result[0].images;
        const imageUrl = images[images.length - 1];

        try {
          const response = await fetch(imageUrl);
          const arrayBuffer = await response.arrayBuffer();
          const buffer = Buffer.from(arrayBuffer);
          resolve(buffer);
        } catch (error) {
          console.error(`Error fetching image from URL: ${imageUrl}`, error);
          resolve(null);
        }
      });
    });
  }

  // First try: artist name + record name
  let imageBuffer = await searchImage(`${artist} ${record}`);
  
  // If image not found, retry with just record name
  if (!imageBuffer) {
    imageBuffer = await searchImage(record);
  }

  return imageBuffer;
}

// Read from an excel sheet and also create a table adding one cover at once
async function loadWorkbook() {
  const workbook = new Exceljs.Workbook();
  await workbook.xlsx.readFile('C:\\ .xlsx');
  const worksheet = workbook.getWorksheet(1);

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          margin: { top: 0, right: 0, bottom: 0, left: 0 }
        }
      },
      children: []
    }]
  });

  const tableRows = [];
  let currentRow = [];

  for (let i = 1; i <= worksheet.rowCount; i++) { 
    const row = worksheet.getRow(i);
    const artist = row.getCell(1).value;
    const record = row.getCell(2).value;

    await sleep(850);

    const imageBuffer = await getTrackImage(artist, record);
    let cell;

    if (imageBuffer) {
    const paragraphImage = new Paragraph({
    children: [new ImageRun({
        data: imageBuffer,
        transformation: {
        width: 140,
        height: 140,
        },
    })],
    alignment: AlignmentType.CENTER,
    });

    const paragraphTitle = new Paragraph({
    children: [new TextRun({ text: record, bold: true })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 100 }, // espacio antes del texto
    });

    const paragraphArtist = new Paragraph({
    children: [new TextRun(artist)],
    alignment: AlignmentType.CENTER,
    });

    cell = new TableCell({
    children: [paragraphImage, paragraphTitle, paragraphArtist],
    width: { size: 20, type: WidthType.PERCENTAGE },
    margins: { top: 100, bottom: 100, left: 100, right: 100 },
    });

    console.log(`✅ Cover succesfully inserted: ${record} - ${artist}`);
    } else {
    cell = new TableCell({
        children: [new Paragraph(`${artist} - ${record}`)],
        width: { size: 20, type: WidthType.PERCENTAGE },
    });

    console.log(`⚠️ No image found: ${record} - ${artist}`);
    }

    currentRow.push(cell);

    if (currentRow.length === 5) {
    tableRows.push(new TableRow({ children: currentRow }));
    currentRow = [];
    }
  }


  if (currentRow.length > 0) {
    while (currentRow.length < 5) {
      currentRow.push(new TableCell({
        children: [new Paragraph('')],
        width: { size: 20, type: WidthType.PERCENTAGE }
      }));
    }
    tableRows.push(new TableRow({ children: currentRow }));
  }

  const table = new Table({
    rows: tableRows,
    width: {
      size: 100,
      type: WidthType.PERCENTAGE,
    },
  });

  doc.addSection({ children: [table] });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync("covers-output.docx", buffer);
  console.log("Succesfully exported: covers-output.docx");
}


loadWorkbook();


