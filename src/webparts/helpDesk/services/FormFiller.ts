import { PDFDocument, PDFFont, PDFPage, StandardFonts, rgb } from 'pdf-lib';
import { ITravelRequest } from './TravelSPService';

export interface ITravelFormFieldMapping {
  readonly tourApproval: {
    readonly requestNumber: keyof ITravelRequest;
    readonly company: null;
    readonly division: ReadonlyArray<keyof ITravelRequest>;
    readonly name: ReadonlyArray<keyof ITravelRequest>;
    readonly designation: ReadonlyArray<keyof ITravelRequest>;
    readonly purpose: keyof ITravelRequest;
    readonly origin: keyof ITravelRequest;
    readonly destination: keyof ITravelRequest;
    readonly dateOfJourney: keyof ITravelRequest;
    readonly returnDate: keyof ITravelRequest;
    readonly travelPlanMode: ReadonlyArray<keyof ITravelRequest>;
    readonly travelArrangement: keyof ITravelRequest;
    readonly accommodationArrangement: keyof ITravelRequest;
    readonly advanceRequired: keyof ITravelRequest;
    readonly advanceAmount: keyof ITravelRequest;
    readonly advanceCurrency: ReadonlyArray<keyof ITravelRequest>;
    readonly submissionDate: keyof ITravelRequest;
    readonly requestedBy: ReadonlyArray<keyof ITravelRequest>;
  };
  readonly travelJustification: {
    readonly name: ReadonlyArray<keyof ITravelRequest>;
    readonly employeeCode: keyof ITravelRequest;
    readonly designation: ReadonlyArray<keyof ITravelRequest>;
    readonly tourApprovalRefNo: keyof ITravelRequest;
    readonly dateOfSubmission: keyof ITravelRequest;
    readonly anticipatedTravelDate: ReadonlyArray<keyof ITravelRequest>;
    readonly conferenceMeeting: ReadonlyArray<keyof ITravelRequest>;
    readonly destinationCityCountry: keyof ITravelRequest;
    readonly totalAnticipatedCost: {
      readonly amount: ReadonlyArray<keyof ITravelRequest>;
      readonly currency: ReadonlyArray<keyof ITravelRequest>;
    };
    readonly selfOrTeam: null;
    readonly specificBusinessPurpose: keyof ITravelRequest;
    readonly tripBenefitCompany: keyof ITravelRequest;
    readonly meetingFocus: null;
    readonly objectiveAccomplish: null;
    readonly businessImpact: null;
  };
}

/**
 * Single mapping object: PDF field -> real property name(s) on ITravelRequest.
 * Contains ONLY ITravelRequest property keys (or null when no SharePoint field exists).
 */
export const TRAVEL_FORM_FIELD_MAP: ITravelFormFieldMapping = {
  tourApproval: {
    requestNumber: 'travelNumber',
    company: null,
    division: ['department', 'du', 'businessUnit'],
    name: ['requestedBy', 'employeeName'],
    designation: ['designation'],
    purpose: 'purpose',
    origin: 'origin',
    destination: 'destination',
    dateOfJourney: 'departureDate',
    returnDate: 'returnDate',
    travelPlanMode: ['modeOfTransport', 'travelClass', 'tripType'],
    travelArrangement: 'travelArrangedByCompany',
    accommodationArrangement: 'accommodationArrangedByCompany',
    advanceRequired: 'travelAdvanceRequired',
    advanceAmount: 'advanceAmount',
    advanceCurrency: ['forexExchange', 'currency'],
    submissionDate: 'created',
    requestedBy: ['requestedBy', 'employeeName']
  },
  travelJustification: {
    name: ['requestedBy', 'employeeName'],
    employeeCode: 'employeeId',
    designation: ['designation'],
    tourApprovalRefNo: 'travelNumber',
    dateOfSubmission: 'created',
    anticipatedTravelDate: ['departureDate', 'returnDate'],
    conferenceMeeting: ['projectName', 'projectCode', 'subproject'],
    destinationCityCountry: 'destination',
    totalAnticipatedCost: {
      amount: ['anticipatedCost', 'estimatedCost'],
      currency: ['forexExchange', 'currency']
    },
    selfOrTeam: null,
    specificBusinessPurpose: 'purpose',
    tripBenefitCompany: 'justification',
    meetingFocus: null,
    objectiveAccomplish: null,
    businessImpact: null
  }
};

interface ITextBox {
  x: number;
  y: number;
  width: number;
  height: number;
  maxFontSize?: number;
  minFontSize?: number;
  multiline?: boolean;
  paddingX?: number;
  paddingY?: number;
  valign?: 'middle' | 'top' | 'baseline';
  align?: 'left' | 'center';
}

const MONTH_INDEX: { [m: string]: number } = {
  jan: 0,
  feb: 1,
  mar: 2,
  apr: 3,
  may: 4,
  jun: 5,
  jul: 6,
  aug: 7,
  sep: 8,
  oct: 9,
  nov: 10,
  dec: 11
};

export const isTravelStatusMdApproved = (status?: string): boolean => {
  const lower = (status || '').toLowerCase().trim();
  if (!lower || lower.indexOf('reject') !== -1 || lower.indexOf('cancel') !== -1) {
    return false;
  }
  return lower === 'approved' || lower === 'md approved' || lower.indexOf('md') !== -1;
};

const readStringProp = (travel: ITravelRequest, key: keyof ITravelRequest | null): string => {
  if (!key || !travel) return '';
  const val = travel[key];
  if (val === undefined || val === null) return '';
  return String(val).trim();
};

const readFirstStringProp = (
  travel: ITravelRequest,
  keys: ReadonlyArray<keyof ITravelRequest>
): string => {
  for (let i = 0; i < keys.length; i++) {
    const val = readStringProp(travel, keys[i]);
    if (val) return val;
  }
  return '';
};

const readNumberProp = (
  travel: ITravelRequest,
  keys: ReadonlyArray<keyof ITravelRequest>
): number | undefined => {
  for (let i = 0; i < keys.length; i++) {
    const raw = travel[keys[i]];
    if (typeof raw === 'number' && !isNaN(raw)) {
      return raw;
    }
    if (typeof raw === 'string' && raw.trim() !== '') {
      const parsed = Number(raw.trim());
      if (!isNaN(parsed)) return parsed;
    }
  }
  return undefined;
};

const parseDateValue = (raw?: string): Date | null => {
  if (!raw) return null;
  const s = raw.trim();
  if (!s) return null;

  // ISO YYYY-MM-DD (avoid UTC midnight shifting local day)
  const isoMatch = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/);
  if (isoMatch) {
    const yr = Number(isoMatch[1]);
    const mo = Number(isoMatch[2]) - 1;
    const dy = Number(isoMatch[3]);
    const dt = new Date(yr, mo, dy);
    if (!isNaN(dt.getTime()) && dt.getFullYear() === yr && dt.getMonth() === mo && dt.getDate() === dy) {
      return dt;
    }
  }

  // DD MMM YYYY or DD/MM/YYYY or DD-MM-YYYY
  const parts = s.split(/[-/\s]+/);
  if (parts.length === 3 && parts[2].length === 4) {
    const dy = Number(parts[0]);
    const yr = Number(parts[2]);
    const mKey = parts[1].toLowerCase().slice(0, 3);
    const mo = isNaN(Number(parts[1])) ? MONTH_INDEX[mKey] : Number(parts[1]) - 1;
    if (!isNaN(dy) && !isNaN(yr) && mo !== undefined && mo >= 0 && mo < 12) {
      const dt = new Date(yr, mo, dy);
      if (!isNaN(dt.getTime()) && dt.getFullYear() === yr && dt.getMonth() === mo && dt.getDate() === dy) {
        return dt;
      }
    }
  }

  const parsed = new Date(s);
  return isNaN(parsed.getTime()) ? null : parsed;
};

const formatDateDdMmYyyy = (raw?: string): string => {
  const dt = parseDateValue(raw);
  if (!dt) return '';
  const dd = ('0' + String(dt.getDate())).slice(-2);
  const mm = ('0' + String(dt.getMonth() + 1)).slice(-2);
  const yyyy = String(dt.getFullYear());
  return `${dd}/${mm}/${yyyy}`;
};

const calculateInclusiveDays = (depRaw?: string, retRaw?: string): string => {
  const d1 = parseDateValue(depRaw);
  const d2 = parseDateValue(retRaw);
  if (!d1 || !d2) return '';
  const utc1 = Date.UTC(d1.getFullYear(), d1.getMonth(), d1.getDate());
  const utc2 = Date.UTC(d2.getFullYear(), d2.getMonth(), d2.getDate());
  const diffDays = Math.round(Math.abs(utc2 - utc1) / (1000 * 60 * 60 * 24)) + 1;
  return diffDays > 0 ? String(diffDays) : '';
};

const formatDestination = (raw?: string): string => {
  if (!raw) return '';
  return raw
    .split(',')
    .map(p => p.trim())
    .filter(p => p.length > 0)
    .join(', ');
};

const formatAmountWithCurrency = (amount?: number, currency?: string): string => {
  if (amount === undefined || amount === null || isNaN(amount) || amount <= 0) {
    return '';
  }
  const formattedAmt = amount.toLocaleString('en-IN');
  const curr = (currency || '').trim();
  return curr ? `${curr} ${formattedAmt}` : formattedAmt;
};

const joinUniqueParts = (parts: string[], separator: string): string => {
  const seen: string[] = [];
  for (let i = 0; i < parts.length; i++) {
    const clean = parts[i].trim();
    if (clean && seen.indexOf(clean) === -1) {
      seen.push(clean);
    }
  }
  return seen.join(separator);
};

const sanitizeForWinAnsi = (input: string): string => {
  if (!input) return '';
  const normalized = input
    .replace(/\r\n?/g, '\n')
    .replace(/\t/g, ' ')
    .replace(/₹/g, 'INR ')
    .replace(/[–—]/g, '-')
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/•/g, '-');

  let out = '';
  for (let i = 0; i < normalized.length; i++) {
    const code = normalized.charCodeAt(i);
    if (code === 10 || (code >= 32 && code <= 126) || (code >= 160 && code <= 255)) {
      out += normalized.charAt(i);
    }
  }
  return out;
};

const wrapLinesToWidth = (
  text: string,
  font: PDFFont,
  fontSize: number,
  maxWidth: number
): string[] => {
  const paragraphs = text.split('\n');
  const lines: string[] = [];

  for (let p = 0; p < paragraphs.length; p++) {
    const para = paragraphs[p].trim();
    if (!para) {
      if (paragraphs.length > 1) lines.push('');
      continue;
    }

    const words = para.split(/\s+/);
    let currentLine = '';

    for (let w = 0; w < words.length; w++) {
      const word = words[w];
      const candidate = currentLine ? `${currentLine} ${word}` : word;
      if (font.widthOfTextAtSize(candidate, fontSize) <= maxWidth) {
        currentLine = candidate;
      } else {
        if (currentLine) {
          lines.push(currentLine);
          currentLine = '';
        }
        // Hard-break long unbroken token if wider than box
        if (font.widthOfTextAtSize(word, fontSize) <= maxWidth) {
          currentLine = word;
        } else {
          let chunk = '';
          for (let c = 0; c < word.length; c++) {
            const nextChunk = chunk + word.charAt(c);
            if (font.widthOfTextAtSize(nextChunk, fontSize) <= maxWidth) {
              chunk = nextChunk;
            } else {
              if (chunk) lines.push(chunk);
              chunk = word.charAt(c);
            }
          }
          currentLine = chunk;
        }
      }
    }
    if (currentLine) {
      lines.push(currentLine);
    }
  }

  return lines;
};

const truncateLineToWidth = (
  line: string,
  font: PDFFont,
  fontSize: number,
  maxWidth: number
): string => {
  if (font.widthOfTextAtSize(line, fontSize) <= maxWidth) return line;
  const suffix = '...';
  let trimmed = line;
  while (trimmed.length > 0 && font.widthOfTextAtSize(trimmed + suffix, fontSize) > maxWidth) {
    trimmed = trimmed.slice(0, -1);
  }
  return trimmed ? trimmed + suffix : '';
};

const drawTextInBox = (
  page: PDFPage,
  rawText: string,
  box: ITextBox,
  font: PDFFont
): void => {
  const text = sanitizeForWinAnsi(rawText).trim();
  if (!text) return;

  const padX = box.paddingX !== undefined ? box.paddingX : 4;
  const padY = box.paddingY !== undefined ? box.paddingY : 2.5;
  const availWidth = Math.max(10, box.width - padX * 2);
  const availHeight = Math.max(8, box.height - padY * 2);
  const maxSize = box.maxFontSize !== undefined ? box.maxFontSize : 9.5;
  const minSize = box.minFontSize !== undefined ? box.minFontSize : 6;
  const multiline = Boolean(box.multiline);
  const textColor = rgb(0.06, 0.09, 0.16);

  if (!multiline) {
    let fontSize = maxSize;
    while (fontSize > minSize && font.widthOfTextAtSize(text, fontSize) > availWidth) {
      fontSize -= 0.5;
    }

    if (font.widthOfTextAtSize(text, fontSize) <= availWidth) {
      const textWidth = font.widthOfTextAtSize(text, fontSize);
      const drawX =
        box.align === 'center'
          ? box.x + Math.max(padX, (box.width - textWidth) / 2)
          : box.x + padX;
      const drawY =
        box.valign === 'baseline'
          ? box.y
          : box.valign === 'top'
          ? box.y + box.height - padY - fontSize
          : box.y + (box.height - fontSize * 0.72) / 2;
      page.drawText(text, { x: drawX, y: drawY, size: fontSize, font, color: textColor });
      return;
    }

    // If still too wide at minSize and height permits 2 lines, wrap cleanly
    const lineHeight = fontSize * 1.18;
    if (availHeight >= lineHeight * 1.9) {
      const wrapped = wrapLinesToWidth(text, font, fontSize, availWidth);
      const maxLines = Math.max(1, Math.floor(availHeight / lineHeight));
      const linesToDraw = wrapped.slice(0, maxLines);
      if (wrapped.length > maxLines && linesToDraw.length > 0) {
        linesToDraw[linesToDraw.length - 1] = truncateLineToWidth(
          linesToDraw[linesToDraw.length - 1],
          font,
          fontSize,
          availWidth
        );
      }
      const totalBlockH = linesToDraw.length * lineHeight;
      let startY = box.y + box.height - padY - fontSize * 0.85;
      if (box.valign !== 'top' && availHeight > totalBlockH) {
        startY = box.y + (box.height + totalBlockH) / 2 - fontSize * 0.95;
      }
      for (let i = 0; i < linesToDraw.length; i++) {
        page.drawText(linesToDraw[i], {
          x: box.x + padX,
          y: startY - i * lineHeight,
          size: fontSize,
          font,
          color: textColor
        });
      }
      return;
    }

    const clipped = truncateLineToWidth(text, font, fontSize, availWidth);
    const drawY = box.y + (box.height - fontSize * 0.72) / 2;
    page.drawText(clipped, { x: box.x + padX, y: drawY, size: fontSize, font, color: textColor });
    return;
  }

  // Multi-line wrapped box: shrink font size until all lines fit box height
  let chosenSize = maxSize;
  let chosenLines = wrapLinesToWidth(text, font, chosenSize, availWidth);
  while (chosenSize > minSize) {
    const lh = chosenSize * 1.2;
    if (chosenLines.length * lh <= availHeight) {
      break;
    }
    chosenSize -= 0.5;
    chosenLines = wrapLinesToWidth(text, font, chosenSize, availWidth);
  }

  const lineHeight = chosenSize * 1.2;
  const maxLines = Math.max(1, Math.floor(availHeight / lineHeight));
  const finalLines = chosenLines.slice(0, maxLines);
  if (chosenLines.length > maxLines && finalLines.length > 0) {
    finalLines[finalLines.length - 1] = truncateLineToWidth(
      finalLines[finalLines.length - 1],
      font,
      chosenSize,
      availWidth
    );
  }

  const startY = box.y + box.height - padY - chosenSize * 0.9;
  for (let i = 0; i < finalLines.length; i++) {
    if (!finalLines[i]) continue;
    page.drawText(finalLines[i], {
      x: box.x + padX,
      y: startY - i * lineHeight,
      size: chosenSize,
      font,
      color: textColor
    });
  }
};

const drawVectorCheckmark = (page: PDFPage, x: number, y: number): void => {
  const color = rgb(0.06, 0.09, 0.16);
  page.drawLine({
    start: { x, y: y + 3.2 },
    end: { x: x + 2.8, y },
    thickness: 1.4,
    color
  });
  page.drawLine({
    start: { x: x + 2.8, y },
    end: { x: x + 7.8, y: y + 6.5 },
    thickness: 1.4,
    color
  });
};

const maskRectWhite = (page: PDFPage, x: number, y: number, width: number, height: number): void => {
  page.drawRectangle({
    x,
    y,
    width,
    height,
    color: rgb(1, 1, 1)
  });
};

const tryFillAcroForm = (pdfDoc: PDFDocument, valuesByName: { [fieldName: string]: string }): boolean => {
  const form = pdfDoc.getForm();
  const fields = form.getFields();
  if (fields.length === 0) return false;

  for (let i = 0; i < fields.length; i++) {
    const field = fields[i];
    const name = field.getName();
    if (valuesByName[name] !== undefined) {
      try {
        const tf = form.getTextField(name);
        tf.setText(sanitizeForWinAnsi(valuesByName[name]));
      } catch {
        // Non-text field or read-only
      }
    }
  }
  return true;
};

/**
 * Generates an in-memory filled copy of Corporate_Tour_Approval.pdf.
 * Returns the unmodified template bytes unless status is MD Approved.
 */
export const fillTourApprovalPdf = async (
  templateBytes: ArrayBuffer | Uint8Array,
  travel: ITravelRequest
): Promise<Uint8Array> => {
  const rawBytes = templateBytes instanceof Uint8Array ? templateBytes : new Uint8Array(templateBytes);
  if (!travel || !isTravelStatusMdApproved(travel.status)) {
    return rawBytes;
  }

  const pdfDoc = await PDFDocument.load(rawBytes);
  const map = TRAVEL_FORM_FIELD_MAP.tourApproval;

  const requestNumber = readStringProp(travel, map.requestNumber);
  const division = joinUniqueParts(
    map.division.map(k => readStringProp(travel, k)),
    ' / '
  );
  const employeeName = readFirstStringProp(travel, map.name);
  const designation = readFirstStringProp(travel, map.designation);
  const purpose = readStringProp(travel, map.purpose);
  const origin = readStringProp(travel, map.origin);
  const destination = formatDestination(readStringProp(travel, map.destination));
  const depDate = formatDateDdMmYyyy(readStringProp(travel, map.dateOfJourney));
  const retDate = formatDateDdMmYyyy(readStringProp(travel, map.returnDate));
  const totalDays = calculateInclusiveDays(
    readStringProp(travel, map.dateOfJourney),
    readStringProp(travel, map.returnDate)
  );
  const modeBase = readStringProp(travel, map.travelPlanMode[0]);
  const modeClass = readStringProp(travel, map.travelPlanMode[1]);
  const tripType = readStringProp(travel, map.travelPlanMode[2]);
  const modeLabel = modeBase
    ? `${modeBase}${modeClass ? ` (${modeClass})` : ''}${tripType ? ` - ${tripType}` : ''}`
    : joinUniqueParts([tripType, modeClass], ' - ');
  const submissionDate = formatDateDdMmYyyy(readStringProp(travel, map.submissionDate));
  const requestedBy = readFirstStringProp(travel, map.requestedBy);

  if (
    tryFillAcroForm(pdfDoc, {
      requestNumber,
      division,
      name: employeeName,
      designation,
      purpose,
      origin,
      destination,
      dateOfJourney: depDate,
      returnDate: retDate,
      totalDays,
      submissionDate,
      requestedBy
    })
  ) {
    return pdfDoc.save();
  }

  const page = pdfDoc.getPages()[0];
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
  const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);

  // Header Sl. No (replace RFMTVMP with travelNumber when present)
  if (requestNumber) {
    maskRectWhite(page, 470, 742, 75, 16);
    drawTextInBox(
      page,
      requestNumber,
      { x: 471, y: 745.7, width: 75, height: 18, maxFontSize: 10.5, minFontSize: 7, paddingX: 2, valign: 'baseline' },
      fontBold
    );
  }

  // Row 1: COMPANY (left blank — not stored) | DIVISION
  if (division) {
    drawTextInBox(
      page,
      division,
      { x: 409.8, y: 712.5, width: 138, height: 25.2, maxFontSize: 9.5, minFontSize: 6.5, multiline: true },
      font
    );
  }

  // Row 2: NAME
  if (employeeName) {
    drawTextInBox(
      page,
      employeeName,
      { x: 171.4, y: 689.5, width: 376.5, height: 22.8, maxFontSize: 10, minFontSize: 7 },
      font
    );
  }

  // Row 3: DESIGNATION
  if (designation) {
    drawTextInBox(
      page,
      designation,
      { x: 171.4, y: 664, width: 376.5, height: 25.2, maxFontSize: 9.5, minFontSize: 7 },
      font
    );
  }

  // Row 4: PURPOSE Of the travel
  if (purpose) {
    drawTextInBox(
      page,
      purpose,
      { x: 171.4, y: 627.5, width: 376.5, height: 36.2, maxFontSize: 9, minFontSize: 6, multiline: true, paddingY: 3 },
      font
    );
  }

  // Row 5: Origin | Destination
  if (origin) {
    drawTextInBox(
      page,
      origin,
      { x: 171.4, y: 605.4, width: 138.8, height: 21.8, maxFontSize: 9.5, minFontSize: 6.5 },
      font
    );
  }
  if (destination) {
    drawTextInBox(
      page,
      destination,
      { x: 381, y: 605.4, width: 167, height: 21.8, maxFontSize: 9.5, minFontSize: 6.5 },
      font
    );
  }

  // Row 6: Date of journey | Return
  if (depDate) {
    drawTextInBox(
      page,
      depDate,
      { x: 171.4, y: 583.3, width: 138.8, height: 21.8, maxFontSize: 9.5, minFontSize: 7 },
      font
    );
  }
  if (retDate) {
    drawTextInBox(
      page,
      retDate,
      { x: 381, y: 583.3, width: 167, height: 21.8, maxFontSize: 9.5, minFontSize: 7 },
      font
    );
  }

  // TRAVEL PLAN Row 1 (Outward): Date | Mode of Transport | From | To
  if (depDate) {
    drawTextInBox(
      page,
      depDate,
      { x: 66.7, y: 512.8, width: 108.5, height: 34.2, maxFontSize: 9, minFontSize: 6.5, align: 'center' },
      font
    );
  }
  if (modeLabel) {
    drawTextInBox(
      page,
      modeLabel,
      { x: 175.8, y: 512.8, width: 129.4, height: 34.2, maxFontSize: 8.5, minFontSize: 6, multiline: true, paddingY: 4 },
      font
    );
  }
  if (origin) {
    drawTextInBox(
      page,
      origin,
      { x: 305.9, y: 512.8, width: 119, height: 34.2, maxFontSize: 8.5, minFontSize: 6, multiline: true, paddingY: 4 },
      font
    );
  }
  if (destination) {
    drawTextInBox(
      page,
      destination,
      { x: 425.4, y: 512.8, width: 122.5, height: 34.2, maxFontSize: 8.5, minFontSize: 6, multiline: true, paddingY: 4 },
      font
    );
  }

  // TRAVEL PLAN Row 2 (Return leg if returnDate is present)
  if (retDate) {
    drawTextInBox(
      page,
      retDate,
      { x: 66.7, y: 478, width: 108.5, height: 34.5, maxFontSize: 9, minFontSize: 6.5, align: 'center' },
      font
    );
    if (modeLabel) {
      drawTextInBox(
        page,
        modeLabel,
        { x: 175.8, y: 478, width: 129.4, height: 34.5, maxFontSize: 8.5, minFontSize: 6, multiline: true, paddingY: 4 },
        font
      );
    }
    if (destination) {
      drawTextInBox(
        page,
        destination,
        { x: 305.9, y: 478, width: 119, height: 34.5, maxFontSize: 8.5, minFontSize: 6, multiline: true, paddingY: 4 },
        font
      );
    }
    if (origin) {
      drawTextInBox(
        page,
        origin,
        { x: 425.4, y: 478, width: 122.5, height: 34.5, maxFontSize: 8.5, minFontSize: 6, multiline: true, paddingY: 4 },
        font
      );
    }
  }

  // Total Number of days :
  if (totalDays) {
    drawTextInBox(
      page,
      totalDays,
      { x: 368, y: 466.2, width: 80, height: 14, maxFontSize: 10, minFontSize: 7, valign: 'baseline' },
      fontBold
    );
  }

  // Arrangement: template has preprinted checkmarks next to "Company" (x=358.5, y=439.1 & y=410.8)
  const travelArranged = Boolean(travel[map.travelArrangement]);
  if (!travelArranged) {
    maskRectWhite(page, 357, 437, 12, 13);
    drawVectorCheckmark(page, 436, 440);
  }
  const accommodationArranged = Boolean(travel[map.accommodationArrangement]);
  if (!accommodationArranged) {
    maskRectWhite(page, 357, 408.5, 12, 13);
    drawVectorCheckmark(page, 436, 411.5);
  }

  // Tour Advance Required (template preprints "No", "Not Required", "Not Applicable")
  const advanceRequired = Boolean(travel[map.advanceRequired]);
  if (advanceRequired) {
    maskRectWhite(page, 184, 385, 22, 11);
    drawTextInBox(
      page,
      'Yes',
      { x: 184.5, y: 384, width: 40, height: 13.5, maxFontSize: 10, minFontSize: 8, paddingX: 0 },
      font
    );

    const advAmt = readNumberProp(travel, [map.advanceAmount]);
    const advCurr = readFirstStringProp(travel, map.advanceCurrency);
    const advText = formatAmountWithCurrency(advAmt, advCurr);
    const isForex = advCurr && advCurr.toUpperCase() !== 'INR';

    if (advText) {
      if (isForex) {
        maskRectWhite(page, 309, 344, 80, 14);
        drawTextInBox(
          page,
          advText,
          { x: 309, y: 339.8, width: 235, height: 22.5, maxFontSize: 9.5, minFontSize: 7 },
          font
        );
      } else {
        maskRectWhite(page, 309, 366, 80, 14);
        drawTextInBox(
          page,
          advText,
          { x: 309, y: 362.8, width: 235, height: 20.5, maxFontSize: 9.5, minFontSize: 7 },
          font
        );
      }
      maskRectWhite(page, 309, 293, 95, 15);
      drawTextInBox(
        page,
        advText,
        { x: 309, y: 286.6, width: 235, height: 26.8, maxFontSize: 9.5, minFontSize: 7 },
        fontBold
      );
    } else {
      // Advance is Yes but amount not recorded — clear misleading "Not Required" / "Not Applicable"
      maskRectWhite(page, 309, 366, 80, 14);
      maskRectWhite(page, 309, 344, 80, 14);
      maskRectWhite(page, 309, 320, 80, 14);
      maskRectWhite(page, 309, 293, 95, 15);
    }
  }

  // Date row (submission date)
  if (submissionDate) {
    drawTextInBox(
      page,
      submissionDate,
      { x: 184.2, y: 265.5, width: 121, height: 20.8, maxFontSize: 9.5, minFontSize: 7 },
      font
    );
  }

  // Requested by :
  if (requestedBy) {
    drawTextInBox(
      page,
      requestedBy,
      { x: 392, y: 244.6, width: 152, height: 16, maxFontSize: 9.5, minFontSize: 6.5, valign: 'baseline' },
      font
    );
  }

  // Prefers -> Onward and Return by : & Hotel Arrangement
  if (modeLabel) {
    drawTextInBox(
      page,
      modeLabel,
      { x: 217, y: 193.3, width: 86, height: 14, maxFontSize: 8.5, minFontSize: 6, paddingX: 2, valign: 'baseline' },
      font
    );
  }
  drawTextInBox(
    page,
    `: ${accommodationArranged ? 'Company' : 'Self'}`,
    { x: 211.5, y: 179.3, width: 90, height: 14, maxFontSize: 8.5, minFontSize: 6.5, paddingX: 0, valign: 'baseline' },
    font
  );

  // Signature boxes (Traveler's Signature, Administration, UNIT HEAD, HEAD-FINANCE, MANAGING DIRECTOR)
  // are intentionally left empty.

  return pdfDoc.save();
};

/**
 * Generates an in-memory filled copy of Travel_Justification_Form.pdf.
 * Returns the unmodified template bytes unless status is MD Approved.
 */
export const fillTravelJustificationPdf = async (
  templateBytes: ArrayBuffer | Uint8Array,
  travel: ITravelRequest
): Promise<Uint8Array> => {
  const rawBytes = templateBytes instanceof Uint8Array ? templateBytes : new Uint8Array(templateBytes);
  if (!travel || !isTravelStatusMdApproved(travel.status)) {
    return rawBytes;
  }

  const pdfDoc = await PDFDocument.load(rawBytes);
  const map = TRAVEL_FORM_FIELD_MAP.travelJustification;

  const employeeName = readFirstStringProp(travel, map.name);
  const employeeCode = readStringProp(travel, map.employeeCode);
  const designation = readFirstStringProp(travel, map.designation);
  const tourRefNo = readStringProp(travel, map.tourApprovalRefNo);
  const dateOfSubmission = formatDateDdMmYyyy(readStringProp(travel, map.dateOfSubmission));

  const depFormatted = formatDateDdMmYyyy(readStringProp(travel, map.anticipatedTravelDate[0]));
  const retFormatted = formatDateDdMmYyyy(readStringProp(travel, map.anticipatedTravelDate[1]));
  const anticipatedTravelDate = joinUniqueParts([depFormatted, retFormatted], ' - ');

  const projectName = readStringProp(travel, map.conferenceMeeting[0]);
  const projectCode = readStringProp(travel, map.conferenceMeeting[1]);
  const subproject = readStringProp(travel, map.conferenceMeeting[2]);
  let conferenceMeeting = projectName;
  if (projectCode) {
    conferenceMeeting = conferenceMeeting ? `${conferenceMeeting} (${projectCode})` : projectCode;
  }
  if (subproject) {
    conferenceMeeting = conferenceMeeting ? `${conferenceMeeting} - ${subproject}` : subproject;
  }

  const destinationCityCountry = formatDestination(readStringProp(travel, map.destinationCityCountry));

  const costAmount = readNumberProp(travel, map.totalAnticipatedCost.amount);
  const costCurrency = readFirstStringProp(travel, map.totalAnticipatedCost.currency);
  const totalAnticipatedCost = formatAmountWithCurrency(costAmount, costCurrency);

  const specificBusinessPurpose = readStringProp(travel, map.specificBusinessPurpose);
  const tripBenefitCompany = readStringProp(travel, map.tripBenefitCompany);

  if (
    tryFillAcroForm(pdfDoc, {
      name: employeeName,
      employeeCode,
      designation,
      tourApprovalRefNo: tourRefNo,
      dateOfSubmission,
      anticipatedTravelDate,
      conferenceMeeting,
      destinationCityCountry,
      totalAnticipatedCost,
      specificBusinessPurpose,
      tripBenefitCompany
    })
  ) {
    return pdfDoc.save();
  }

  const page = pdfDoc.getPages()[0];
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);

  // Header Grid
  if (employeeName) {
    drawTextInBox(
      page,
      employeeName,
      { x: 194, y: 707.2, width: 151.5, height: 16.8, maxFontSize: 9.5, minFontSize: 6.5 },
      font
    );
  }
  if (employeeCode) {
    drawTextInBox(
      page,
      employeeCode,
      { x: 416, y: 707.2, width: 99.5, height: 16.8, maxFontSize: 9, minFontSize: 6.5 },
      font
    );
  }
  if (designation) {
    drawTextInBox(
      page,
      designation,
      { x: 194, y: 687.7, width: 151.5, height: 19, maxFontSize: 9, minFontSize: 6.5 },
      font
    );
  }
  if (tourRefNo) {
    drawTextInBox(
      page,
      tourRefNo,
      { x: 416, y: 687.7, width: 99.5, height: 19, maxFontSize: 9, minFontSize: 6.5 },
      font
    );
  }
  if (dateOfSubmission) {
    drawTextInBox(
      page,
      dateOfSubmission,
      { x: 416, y: 668.6, width: 99.5, height: 18.6, maxFontSize: 9, minFontSize: 6.5 },
      font
    );
  }

  // a) Travel Plan Details:
  if (anticipatedTravelDate) {
    drawTextInBox(
      page,
      anticipatedTravelDate,
      { x: 260.5, y: 622.2, width: 255, height: 17, maxFontSize: 9.5, minFontSize: 6.5 },
      font
    );
  }
  if (conferenceMeeting) {
    drawTextInBox(
      page,
      conferenceMeeting,
      { x: 260.5, y: 581, width: 255, height: 40.5, maxFontSize: 9.5, minFontSize: 6.5, multiline: true, paddingY: 4 },
      font
    );
  }
  if (destinationCityCountry) {
    drawTextInBox(
      page,
      destinationCityCountry,
      { x: 260.5, y: 564.4, width: 255, height: 16, maxFontSize: 9.5, minFontSize: 6.5 },
      font
    );
  }
  if (totalAnticipatedCost) {
    drawTextInBox(
      page,
      totalAnticipatedCost,
      { x: 260.5, y: 542.4, width: 255, height: 21.5, maxFontSize: 9.5, minFontSize: 6.5 },
      font
    );
  }
  // Self only Travel / With team: not stored in SharePoint list -> left blank

  // b) Travel Purpose Description:
  if (specificBusinessPurpose) {
    drawTextInBox(
      page,
      specificBusinessPurpose,
      {
        x: 239,
        y: 470,
        width: 276,
        height: 13.4,
        maxFontSize: 8.5,
        minFontSize: 5.5,
        multiline: true,
        paddingX: 3,
        paddingY: 2.2
      },
      font
    );
  }
  if (tripBenefitCompany) {
    drawTextInBox(
      page,
      tripBenefitCompany,
      {
        x: 293,
        y: 457.2,
        width: 222,
        height: 12.4,
        maxFontSize: 8,
        minFontSize: 5.5,
        multiline: true,
        paddingX: 3,
        paddingY: 1
      },
      font
    );
  }
  // Focus / objective / business impact sub-questions not stored separately -> left blank
  // Signature & approval date blocks are intentionally left empty.

  return pdfDoc.save();
};
