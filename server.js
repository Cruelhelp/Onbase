const express = require('express');
const multer = require('multer');
const ExcelJS = require('exceljs');
const path = require('path');
const Papa = require('papaparse');

const app = express();
const upload = multer({ storage: multer.memoryStorage() });

function sendError(res, message, statusCode, isFetchRequest) {
  if (isFetchRequest) {
    return res.status(statusCode).json({ error: message });
  }
  return res.redirect('/?error=' + encodeURIComponent(message));
}

const sampleOrders = [
  {
    orderID: 10248,
    orderDate: '1996-07-04',
    shipCountry: 'France',
    shipCity: 'Reims',
    customerName: 'Paul Henriot'
  },
  {
    orderID: 10249,
    orderDate: '1996-07-05',
    shipCountry: 'Germany',
    shipCity: 'Munster',
    customerName: 'Karin Josephs'
  },
  {
    orderID: 10250,
    orderDate: '1996-07-08',
    shipCountry: 'Brazil',
    shipCity: 'Rio de Janeiro',
    customerName: 'Mario Pontes'
  },
  {
    orderID: 10251,
    orderDate: '1996-07-08',
    shipCountry: 'France',
    shipCity: 'Lyon',
    customerName: 'Mary Saveley'
  },
  {
    orderID: 10252,
    orderDate: '1996-07-09',
    shipCountry: 'Belgium',
    shipCity: 'Charleroi',
    customerName: 'Pascale Cartrain'
  },
  {
    orderID: 10253,
    orderDate: '1996-07-10',
    shipCountry: 'Brazil',
    shipCity: 'Rio de Janeiro',
    customerName: 'Mario Pontes'
  },
  {
    orderID: 10254,
    orderDate: '1996-07-11',
    shipCountry: 'Switzerland',
    shipCity: 'Bern',
    customerName: 'Yang Wang'
  },
  {
    orderID: 10255,
    orderDate: '1996-07-12',
    shipCountry: 'Switzerland',
    shipCity: 'Geneve',
    customerName: 'Michael Holz'
  },
  {
    orderID: 10256,
    orderDate: '1996-07-15',
    shipCountry: 'Brazil',
    shipCity: 'Resende',
    customerName: 'Paula Parente'
  },
  {
    orderID: 10257,
    orderDate: '1996-07-16',
    shipCountry: 'Venezuela',
    shipCity: 'San Cristobal',
    customerName: 'Carlos Hernandez'
  },
  {
    orderID: 10258,
    orderDate: '1996-07-17',
    shipCountry: 'Austria',
    shipCity: 'Graz',
    customerName: 'Roland Mendel'
  },
  {
    orderID: 10259,
    orderDate: '1996-07-18',
    shipCountry: 'Mexico',
    shipCity: 'Mexico D.F.',
    customerName: 'Francisco Chang'
  },
  {
    orderID: 10260,
    orderDate: '1996-07-19',
    shipCountry: 'Germany',
    shipCity: 'Koln',
    customerName: 'Henriette Pfalzheim'
  },
  {
    orderID: 10261,
    orderDate: '1996-07-19',
    shipCountry: 'Brazil',
    shipCity: 'Rio de Janeiro',
    customerName: 'Bernardo Batista'
  },
  {
    orderID: 10262,
    orderDate: '1996-07-22',
    shipCountry: 'USA',
    shipCity: 'Albuquerque',
    customerName: 'Paula Wilson'
  },
  {
    orderID: 10263,
    orderDate: '1996-07-23',
    shipCountry: 'Austria',
    shipCity: 'Graz',
    customerName: 'Roland Mendel'
  },
  {
    orderID: 10264,
    orderDate: '1996-07-24',
    shipCountry: 'Sweden',
    shipCity: 'Brucke',
    customerName: 'Maria Larsson'
  },
  {
    orderID: 10265,
    orderDate: '1996-07-25',
    shipCountry: 'France',
    shipCity: 'Strasbourg',
    customerName: 'Frederique Citeaux'
  },
  {
    orderID: 10266,
    orderDate: '1996-07-26',
    shipCountry: 'Finland',
    shipCity: 'Oulu',
    customerName: 'Pirkko Koskitalo'
  },
  {
    orderID: 10267,
    orderDate: '1996-07-29',
    shipCountry: 'Germany',
    shipCity: 'Munchen',
    customerName: 'Peter Franken'
  },
  {
    orderID: 10268,
    orderDate: '1996-07-30',
    shipCountry: 'Venezuela',
    shipCity: 'Caracas',
    customerName: 'Manuel Pereira'
  },
  {
    orderID: 10269,
    orderDate: '1996-07-31',
    shipCountry: 'USA',
    shipCity: 'Seattle',
    customerName: 'Karl Jablonski'
  },
  {
    orderID: 10270,
    orderDate: '1996-08-01',
    shipCountry: 'Finland',
    shipCity: 'Oulu',
    customerName: 'Pirkko Koskitalo'
  },
  {
    orderID: 10271,
    orderDate: '1996-08-01',
    shipCountry: 'USA',
    shipCity: 'Lander',
    customerName: 'Art Braunschweiger'
  },
  {
    orderID: 10272,
    orderDate: '1996-08-02',
    shipCountry: 'USA',
    shipCity: 'Albuquerque',
    customerName: 'Paula Wilson'
  },
  {
    orderID: 10273,
    orderDate: '1996-08-05',
    shipCountry: 'Germany',
    shipCity: 'Cunewalde',
    customerName: 'Horst Kloss'
  },
  {
    orderID: 10274,
    orderDate: '1996-08-06',
    shipCountry: 'France',
    shipCity: 'Reims',
    customerName: 'Paul Henriot'
  },
  {
    orderID: 10275,
    orderDate: '1996-08-07',
    shipCountry: 'Italy',
    shipCity: 'Bergamo',
    customerName: 'Giovanni Rovelli'
  },
  {
    orderID: 10276,
    orderDate: '1996-08-08',
    shipCountry: 'Mexico',
    shipCity: 'Mexico D.F.',
    customerName: 'Miguel Angel Paolino'
  },
  {
    orderID: 10277,
    orderDate: '1996-08-09',
    shipCountry: 'Germany',
    shipCity: 'Leipzig',
    customerName: 'Alexander Feuer'
  },
  {
    orderID: 10278,
    orderDate: '1996-08-12',
    shipCountry: 'Sweden',
    shipCity: 'Lulea',
    customerName: 'Christina Berglund'
  },
  {
    orderID: 10279,
    orderDate: '1996-08-13',
    shipCountry: 'Germany',
    shipCity: 'Frankfurt a.M.',
    customerName: 'Renate Messner'
  },
  {
    orderID: 10280,
    orderDate: '1996-08-14',
    shipCountry: 'Sweden',
    shipCity: 'Lulea',
    customerName: 'Christina Berglund'
  },
  {
    orderID: 10281,
    orderDate: '1996-08-14',
    shipCountry: 'Spain',
    shipCity: 'Madrid',
    customerName: 'Alejandra Camino'
  },
  {
    orderID: 10282,
    orderDate: '1996-08-15',
    shipCountry: 'Spain',
    shipCity: 'Madrid',
    customerName: 'Alejandra Camino'
  },
  {
    orderID: 10283,
    orderDate: '1996-08-16',
    shipCountry: 'Venezuela',
    shipCity: 'Barquisimeto',
    customerName: 'Carlos Gonzalez'
  },
  {
    orderID: 10284,
    orderDate: '1996-08-19',
    shipCountry: 'Germany',
    shipCity: 'Frankfurt a.M.',
    customerName: 'Renate Messner'
  },
  {
    orderID: 10285,
    orderDate: '1996-08-20',
    shipCountry: 'Germany',
    shipCity: 'Cunewalde',
    customerName: 'Horst Kloss'
  },
  {
    orderID: 10286,
    orderDate: '1996-08-21',
    shipCountry: 'Germany',
    shipCity: 'Cunewalde',
    customerName: 'Horst Kloss'
  },
  {
    orderID: 10287,
    orderDate: '1996-08-22',
    shipCountry: 'Brazil',
    shipCity: 'Rio de Janeiro',
    customerName: 'Janete Limeira'
  },
  {
    orderID: 10288,
    orderDate: '1996-08-23',
    shipCountry: 'Italy',
    shipCity: 'Reggio Emilia',
    customerName: 'Maurizio Moroni'
  },
  {
    orderID: 10289,
    orderDate: '1996-08-26',
    shipCountry: 'UK',
    shipCity: 'London',
    customerName: 'Victoria Ashworth'
  },
  {
    orderID: 10290,
    orderDate: '1996-08-27',
    shipCountry: 'Brazil',
    shipCity: 'Sao Paulo',
    customerName: 'Pedro Afonso'
  },
  {
    orderID: 10291,
    orderDate: '1996-08-27',
    shipCountry: 'Brazil',
    shipCity: 'Rio de Janeiro',
    customerName: 'Bernardo Batista'
  },
  {
    orderID: 10292,
    orderDate: '1996-08-28',
    shipCountry: 'Brazil',
    shipCity: 'Sao Paulo',
    customerName: 'Anabela Domingues'
  },
  {
    orderID: 10293,
    orderDate: '1996-08-29',
    shipCountry: 'Mexico',
    shipCity: 'Mexico D.F.',
    customerName: 'Miguel Angel Paolino'
  },
  {
    orderID: 10294,
    orderDate: '1996-08-30',
    shipCountry: 'USA',
    shipCity: 'Albuquerque',
    customerName: 'Paula Wilson'
  },
  {
    orderID: 10295,
    orderDate: '1996-09-02',
    shipCountry: 'France',
    shipCity: 'Reims',
    customerName: 'Paul Henriot'
  },
  {
    orderID: 10296,
    orderDate: '1996-09-03',
    shipCountry: 'Venezuela',
    shipCity: 'Barquisimeto',
    customerName: 'Carlos Gonzalez'
  },
  {
    orderID: 10297,
    orderDate: '1996-09-04',
    shipCountry: 'France',
    shipCity: 'Strasbourg',
    customerName: 'Frederique Citeaux'
  }
];

app.use(
  express.static(path.join(__dirname, 'public'), {
    index: 'index.html'
  })
);

app.get('/api/SampleData', (req, res) => {
  res.json(sampleOrders);
});

app.post('/', upload.single('excelFile'), async (req, res) => {
  const isFetchRequest = req.get('x-onbase-client') === 'fetch';
  try {
    if (!req.file || !req.file.buffer || req.file.size === 0) {
      return sendError(res, 'Please upload a valid Excel file.', 400, isFetchRequest);
    }
    const originalName = String(req.file.originalname || '');
    const ext = path.extname(originalName).toLowerCase();
    if (ext && ext !== '.xlsx' && ext !== '.csv') {
      return sendError(
        res,
        'Only .xlsx or .csv files are supported. Please save your file as .xlsx or .csv and try again.',
        400,
        isFetchRequest
      );
    }

    const rawFilterInput = req.body.filterValues;
    const filters = parseFilters(rawFilterInput);
    if (!rawFilterInput || String(rawFilterInput).trim().length === 0) {
      return sendError(res, 'Please enter one or more filter values.', 400, isFetchRequest);
    }
    if (filters.length === 0) {
      return sendError(res, 'No valid filters entered.', 400, isFetchRequest);
    }

    if (ext === '.csv') {
      const csvText = req.file.buffer.toString('utf8');
      const parsed = Papa.parse(csvText, { header: true, skipEmptyLines: true });
      const rows = Array.isArray(parsed.data) ? parsed.data : [];
      const headers = parsed.meta && parsed.meta.fields ? parsed.meta.fields : [];

      const filePathHeader = headers.find((h) => normalizeHeader(h) === 'file path') || null;
      if (!filePathHeader) {
        return sendError(
          res,
          "The CSV file does not contain a 'File Path' column.",
          400,
          isFetchRequest
        );
      }

      const filteredRows = rows.filter((row) => containsAny(row[filePathHeader], filters));

      if (filteredRows.length === 0) {
        return sendError(res, 'No records matched the filters you entered.', 400, isFetchRequest);
      }

      const csvOutput = Papa.unparse({
        fields: headers,
        data: filteredRows.map((row) => headers.map((h) => row[h]))
      });

      const fileName = ensureCsvName(req.body.outputFileName);
      res.setHeader('Content-Type', 'text/csv; charset=utf-8');
      res.setHeader('Content-Disposition', 'attachment; filename="' + fileName + '"');
      return res.send(csvOutput);
    }

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(req.file.buffer);

    const worksheet = workbook.worksheets[0];
    if (!worksheet) {
      return sendError(
        res,
        'The Excel file does not contain any worksheets.',
        400,
        isFetchRequest
      );
    }

    const headerRow = worksheet.getRow(1);
    const headers = [];
    headerRow.eachCell((cell) => {
      headers.push(getCellText(cell).trim());
    });

    const filePathCol = headers.findIndex((h) => normalizeHeader(h) === 'file path') + 1;
    if (filePathCol === 0) {
      return sendError(
        res,
        "The Excel file does not contain a 'File Path' column.",
        400,
        isFetchRequest
      );
    }

    const lastCol = headers.length;
    const filteredWorkbook = new ExcelJS.Workbook();
    const filteredSheet = filteredWorkbook.addWorksheet('FilteredDocuments');

    for (let c = 1; c <= lastCol; c += 1) {
      copyCell(headerRow.getCell(c), filteredSheet.getCell(1, c));
    }

    let currentRow = 2;
    let matchCount = 0;

    worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) {
        return;
      }

      const filePathValue = getCellText(row.getCell(filePathCol));
      if (containsAny(filePathValue, filters)) {
        matchCount += 1;
        for (let c = 1; c <= lastCol; c += 1) {
          copyCell(row.getCell(c), filteredSheet.getCell(currentRow, c));
        }
        currentRow += 1;
      }
    });

    if (matchCount === 0) {
      return sendError(res, 'No records matched the filters you entered.', 400, isFetchRequest);
    }

    const fileName = ensureXlsxName(req.body.outputFileName);
    const buffer = await filteredWorkbook.xlsx.writeBuffer();

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader('Content-Disposition', 'attachment; filename="' + fileName + '"');
    return res.send(Buffer.from(buffer));
  } catch (error) {
    console.error(error);
    return sendError(
      res,
      'An unexpected error occurred while processing the file.',
      500,
      isFetchRequest
    );
  }
});

function parseFilters(input) {
  if (!input) {
    return [];
  }
  return input
    .split(/[,;\r\n]+/)
    .map((value) => value.trim())
    .filter(Boolean)
    .map((value) => value.toLowerCase());
}

function normalizeHeader(value) {
  return String(value || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function containsAny(haystack, filters) {
  const lower = String(haystack || '').toLowerCase();
  return filters.some((filter) => lower.includes(filter));
}

function getCellText(cell) {
  if (!cell) {
    return '';
  }
  if (typeof cell.text === 'string' && cell.text.length > 0) {
    return cell.text;
  }
  const value = cell.value;
  if (value === null || value === undefined) {
    return '';
  }
  if (value instanceof Date) {
    return value.toISOString();
  }
  if (typeof value === 'object') {
    if (Array.isArray(value.richText)) {
      return value.richText.map((entry) => entry.text).join('');
    }
    if (typeof value.text === 'string') {
      return value.text;
    }
  }
  return String(value);
}

function copyCell(sourceCell, targetCell) {
  targetCell.value = sourceCell.value;
  if (sourceCell.style && Object.keys(sourceCell.style).length > 0) {
    targetCell.style = JSON.parse(JSON.stringify(sourceCell.style));
  }
}

function ensureXlsxName(input) {
  const rawName = String(input || '').trim();
  if (!rawName) {
    return 'FilteredDocuments.xlsx';
  }

  const safeName = path.basename(rawName);
  const ext = path.extname(safeName);
  if (!ext) {
    return safeName + '.xlsx';
  }
  if (ext.toLowerCase() !== '.xlsx') {
    return safeName.slice(0, -ext.length) + '.xlsx';
  }
  return safeName;
}

function ensureCsvName(input) {
  const rawName = String(input || '').trim();
  if (!rawName) {
    return 'FilteredDocuments.csv';
  }

  const safeName = path.basename(rawName);
  const ext = path.extname(safeName);
  if (!ext) {
    return safeName + '.csv';
  }
  if (ext.toLowerCase() !== '.csv') {
    return safeName.slice(0, -ext.length) + '.csv';
  }
  return safeName;
}

const port = process.env.PORT || 3000;
app.listen(port, () => {
  console.log('OnBaseFilter JS server running on http://localhost:' + port);
});
