import Papa from 'papaparse';
import type { Eye, Patient, Session } from './extract';
import type { HeaderDetails } from './patientheader';
import { buildRow, cellValue, type Layout } from './layout';
import type { ReportImage } from './report';
import { blockPictures, columnIndex, columnName, type SheetData } from './xlsx';

/**
 * Keeping your prep when the list changes on the day: rows copied back out of the cheat sheet are
 * matched by MRN to the latest run sheet, so notes stay with their patients, new patients are added,
 * and patients who have dropped off are kept at the bottom, labelled as cancelled.
 */

/** 'sheet': a row from your prepped Excel file, before any run sheet is loaded. */
export type RowStatus = 'fresh' | 'kept' | 'new' | 'cancelled' | 'sheet';

export interface GridRow {
  /** The run-sheet booking; null for a row that's only on your sheet (cancelled, or no run sheet yet). */
  patient: Patient | null;
  /** Identifies a row without a booking, e.g. for keeping focus while editing. */
  id?: string;
  cells: string[];
  included: boolean;
  status: RowStatus;
  /** Where the patient was on your sheet (1 = first), when the update moved them. */
  movedFrom?: number;
  /** Was in your cancelled rows and is back on the run sheet. */
  reinstated?: boolean;
  /** You've seen this patient's allergy (the run sheet says Y), even without typing the details. */
  allergyAck?: boolean;
  /** Run-sheet values (by column) that differ from what's on your sheet, for you to check. */
  changes: Record<number, string>;
  /** For a cancelled row: the list the patient is on now, if they moved to another one. */
  note?: string;
  /** Screenshots of the patient's IOL report, saved as pictures on their row in your Excel file. */
  reports?: ReportImage[];
  /** Unlocked for changes: every patient starts locked (see isLocked). */
  unlocked?: boolean;
  /** A backfill case you added, not on the run sheet: listed after the main list, before the cancelled. */
  backfill?: boolean;
  /** Cancelled by you (not because the run sheet dropped them): stays cancelled while still on the run sheet. */
  cancelledByYou?: boolean;
  /** What the row was before you cancelled it, to put it back the same. */
  statusBefore?: RowStatus;
  /** Was a backfill case on your sheet and is now booked on the run sheet. */
  fromBackfill?: boolean;
}

export interface MergeSummary {
  kept: number;
  added: number;
  cancelled: number;
  moved: number;
  changed: number;
}

export interface MergeResult {
  rows: GridRow[];
  /** Rows on your sheet before; the copy is padded with blank rows to this length to clear leftovers. */
  padTo: number;
  summary: MergeSummary;
}

export class MergeError extends Error {}

/** First cell of the row that heads the cancelled patients in the copy. */
export const CANCELLED_LABEL = 'CANCELLED';
export const CANCELLED_NOTE = 'Not on the latest run sheet';
/** The note on the row that heads the patients you cancelled yourself (under its own CANCELLED row). */
export const CANCELLED_BY_YOU_NOTE = 'Cancelled on the day';
/** First cell of the row that heads the backfill cases in the copy. */
export const BACKFILL_LABEL = 'BACKFILL';
export const BACKFILL_NOTE = 'Added on the day, not on the run sheet';

/** Which part of the list a row is in. */
export type Section = 'main' | 'backfill' | 'cancelled';

export function sectionOf(r: GridRow): Section {
  return r.status === 'cancelled' ? 'cancelled' : r.backfill ? 'backfill' : 'main';
}

/** The rows in their sections, in order within each: the list, the backfill cases, then the cancelled. */
export function inSections(rows: GridRow[]): GridRow[] {
  const order: Section[] = ['main', 'backfill', 'cancelled'];
  return order.flatMap((section) => rows.filter((r) => sectionOf(r) === section));
}

type Heading = 'backfill' | 'cancelled' | 'cancelledByYou';

/** A row heading a part of the block (BACKFILL, CANCELLED), not a patient: no MRN beside the label. */
function headingOf(cells: string[]): Heading | null {
  const first = (cells.find((c) => c.trim()) ?? '').trim();
  const label = first.match(new RegExp(`^(${CANCELLED_LABEL}|${BACKFILL_LABEL})\\b`, 'i'))?.[1]?.toUpperCase();
  if (!label) return null;
  if (cells.slice(1).some((c) => MRN_LIKE.test(normaliseMrn(c.split(/\s+/)[0] ?? '')))) return null;
  if (label === BACKFILL_LABEL) return 'backfill';
  return cells.some((c) => c.trim().toLowerCase() === CANCELLED_BY_YOU_NOTE.toLowerCase()) ? 'cancelledByYou' : 'cancelled';
}

/** What you type to add a backfill case. */
export interface BackfillDetails {
  mrn: string;
  /** "SURNAME, Given". */
  name: string;
  /** e.g. "70F". */
  ageSex: string;
  eye: Eye;
  procedure: string;
}

/** Why these details can't be added, if they can't: a row needs an MRN and a name to be read back from your sheet. */
export function backfillProblem(details: BackfillDetails): string | null {
  const mrn = normaliseMrn(details.mrn);
  if (!mrn) return 'Type the patient’s MRN.';
  if (!MRN_LIKE.test(mrn)) return 'The MRN should be at least 4 digits, as on the run sheet.';
  if (!/[A-Za-z]/.test(details.name)) return 'Type the patient’s name (e.g. SMITH, Jan).';
  return null;
}

/** A backfill case as a row, its columns filled in from what you typed, like a run-sheet booking's. */
export function backfillRow(details: BackfillDetails, layout: Layout, id: string): GridRow {
  const mrn = details.mrn.trim().replace(/\s+/g, '');
  const name = details.name.trim().replace(/\s+/g, ' ');
  const ageSex = details.ageSex.trim().replace(/\s+/g, '').toUpperCase();
  const procedure = details.procedure.trim();
  const patient = {
    id, raw: { MRN: mrn, PT_NAME: name, PLANNED_PROCEDURE: procedure }, time: '', mrn, name, ageSex,
    patient: [mrn, name, ageSex].filter(Boolean).join(' '), eye: details.eye, procedure, procedureRaw: procedure,
    interpreter: '', diabetic: '', history: '', allergy: '', allergyPending: false, alerts: '', hospitalFlags: [], planNotes: '',
    comment: '', consultant: '', consultantSurname: '', ward: '', admissionType: '', arrival: '', priority: '',
  } satisfies Patient;
  return { patient: null, id, cells: buildRow(patient, layout), included: true, status: 'sheet', backfill: true, unlocked: true, changes: {} };
}

/** Age in whole years on a day, from dates as dd/mm/yyyy; null if either can't be read. */
export function ageOn(dob: string, day: string): number | null {
  const parse = (d: string) => d.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/)?.slice(1).map(Number);
  const [bd, bm, by] = parse(dob) ?? [];
  const [dd, dm, dy] = parse(day) ?? [];
  if (!by || !dy) return null;
  const age = dy - by - (dm < bm || (dm === bm && dd < bd) ? 1 : 0);
  return age >= 0 && age < 130 ? age : null;
}

/**
 * What a screenshot of the patient banner fills in for a backfill case: the MRN, the name as on the
 * run sheet ("SURNAME, First") and the age on the day of the list (the banner has no sex).
 */
export function backfillFromBanner(found: HeaderDetails, day: string): Partial<BackfillDetails> {
  const out: Partial<BackfillDetails> = {};
  if (found.mrn) out.mrn = found.mrn;
  if (found.surname || found.first) out.name = [found.surname.toUpperCase(), found.first].filter(Boolean).join(', ');
  const age = found.dob ? ageOn(found.dob, day) : null;
  if (age !== null) out.ageSex = String(age);
  return out;
}

/** The MRN on a row (from its MRN or Patient column), to find the same patient twice. */
export function rowMrn(r: GridRow, layout: Layout): string {
  try {
    const key = keyColumn(layout);
    return key.read(r.cells[key.index] ?? '');
  } catch {
    return '';
  }
}

export function freshRows(patients: Patient[], layout: Layout): GridRow[] {
  return patients.map((patient) => ({
    patient,
    cells: buildRow(patient, layout),
    included: true,
    status: 'fresh',
    changes: {},
  }));
}

/** Rows pasted from Excel (tab-separated, multi-line cells in quotes), without trailing empty rows. */
export function parsePastedRows(text: string): string[][] {
  // Excel on Windows ends rows with \r\n, so a bare \n is a line break inside a cell (quoted or not).
  // Set it explicitly: guessing from the first line break goes wrong when a cell's comes first.
  const clean = text.replace(/^﻿/, '');
  const newline = clean.includes('\r\n') ? '\r\n' : '\n';
  const result = Papa.parse<string[]>(clean, { delimiter: '\t', newline, skipEmptyLines: false });
  return withoutTrailingBlankRows(result.data.map((row) => row.map((cell) => cell.replace(/\r\n?/g, '\n'))));
}

export function withoutTrailingBlankRows(rows: string[][]): string[][] {
  const out = [...rows];
  while (out.length && isEmptyRow(out[out.length - 1])) out.pop();
  return out;
}

/** True when every row has the same number of cells, as a clean copy from Excel does. */
export function isRectangular(rows: string[][]): boolean {
  return rows.every((row) => row.length === rows[0].length);
}

/**
 * A list straight from your prepped sheet, before the run sheet is loaded: its block of patient rows
 * on the sheet (in the column with most MRNs), from the first MRN to the last.
 */
export function findListBlock(sheet: SheetData, layout: Layout): FoundRows | null {
  const key = keyColumn(layout);
  const width = layout.columns.length;
  const preferred = columnIndex(layout.pasteStart || 'B5');
  const widest = Math.max(0, ...sheet.rows.map((r) => r.length));
  const starts = [preferred, ...Array.from({ length: Math.min(widest, 12) }, (_, i) => i).filter((i) => i !== preferred)];
  let best: FoundRows | null = null;
  for (const start of starts) {
    const isPatient = sheet.rows.map((r) => key.isPatient(r, start));
    const first = isPatient.indexOf(true);
    if (first === -1) continue;
    const last = isPatient.lastIndexOf(true);
    const patients = isPatient.slice(first, last + 1).filter(Boolean).length;
    if (patients > (best?.matches ?? 0)) {
      best = {
        sheet: sheet.name,
        rows: sheet.rows.slice(first, last + 1).map((r) => Array.from({ length: width }, (_, i) => r[start + i] ?? '')),
        cell: `${columnName(start)}${first + 1}`,
        matches: patients,
        others: 0,
        pictures: blockPictures(sheet, first, start, last - first + 1),
      };
    }
  }
  return best;
}

/** Editable rows from a block on your sheet: patients in order, then any under the BACKFILL and CANCELLED rows. */
export function sheetRows(block: string[][], idPrefix: string, pictures: ReportImage[][] = []): GridRow[] {
  let under: Heading | null = null;
  const rows: GridRow[] = [];
  block.forEach((cells, i) => {
    if (isEmptyRow(cells)) return;
    const heading = headingOf(cells);
    if (heading) {
      under = heading;
      return;
    }
    const reports = pictures[i]?.length ? [...pictures[i]] : undefined;
    const row: GridRow = { patient: null, id: `${idPrefix}:${i}`, cells: [...cells], included: true, status: under && under !== 'backfill' ? 'cancelled' : 'sheet', changes: {}, reports };
    if (under === 'backfill') row.backfill = true;
    if (under === 'cancelledByYou') row.cancelledByYou = true;
    rows.push(row);
  });
  return inSections(rows);
}

/** "0001234" and "1234 " match: Excel can drop leading zeros from an MRN-only column. */
export function normaliseMrn(value: string): string {
  const text = value.trim().toUpperCase().replace(/\s+/g, '');
  return /^\d+$/.test(text) ? text.replace(/^0+(?=\d)/, '') : text;
}

/** Which column holds the MRN, and how to read it from that cell. */
interface KeyColumn {
  index: number;
  read: (cell: string) => string;
  /**
   * Whether a sheet row (its block starting at `start`) looks like a patient: an MRN, plus a name
   * after it in a Patient cell, or other text beside an MRN-only column. A number on its own, such
   * as a date in the sheet's heading (Excel keeps dates as numbers like 46310), isn't a patient.
   */
  isPatient: (row: string[], start: number) => boolean;
}

function keyColumn(layout: Layout): KeyColumn {
  const width = layout.columns.length;
  const exact = layout.columns.findIndex((c) => c.source === 'field:mrn' || c.source === 'raw:MRN');
  if (exact !== -1) {
    return {
      index: exact,
      read: normaliseMrn,
      isPatient: (row, start) =>
        MRN_LIKE.test(normaliseMrn(row[start + exact] ?? '')) &&
        row.slice(start, start + width).some((cell, i) => i !== exact && /[A-Za-z]/.test(cell)),
    };
  }
  const patient = layout.columns.findIndex((c) => c.source === 'field:patient');
  if (patient !== -1) {
    const read = (cell: string) => normaliseMrn(cell.trim().split(/\s+/)[0] ?? '');
    return {
      index: patient,
      read,
      isPatient: (row, start) => {
        const cell = row[start + patient] ?? '';
        return MRN_LIKE.test(read(cell)) && /^\s*\S+\s+.*[A-Za-z]/.test(cell);
      },
    };
  }
  throw new MergeError('To match patients, your columns need a Patient or MRN column (Settings → Columns).');
}

export interface FoundRows {
  sheet: string;
  /** Your rows, from the first patient to the last (cancelled ones included), as if copied. */
  rows: string[][];
  /** Where they start in the sheet, e.g. "B5": paste the update back there. */
  cell: string;
  /** How many of them are on this list. */
  matches: number;
  /** Patients on the sheet who aren't on this list (cancelled, or another list's). */
  others: number;
  /** Pictures on each of those rows (e.g. IOL reports), left to right. */
  pictures: ReportImage[][];
}

/**
 * How well a sheet fits a list: patients on this list count for it, others against it, so the
 * sheet made for this list beats another list's sheet that a moved patient also appears on.
 */
function fit(found: FoundRows | null): number {
  return found && found.matches > 0 ? 2 * found.matches - found.others : -Infinity;
}

const MRN_LIKE = /^[A-Z]{0,3}\d{4,}[A-Z]?$/;

/**
 * Finds your prepped rows in a workbook: the sheet (and column) with the most patients from this
 * list, from its first MRN down to its last. Headings above and notes below are left out.
 */
export function findPreppedRows(sheets: SheetData[], session: Session, layout: Layout): FoundRows | null {
  let best: FoundRows | null = null;
  for (const sheet of sheets) {
    const found = findInSheet(sheet, session, layout);
    if (fit(found) > fit(best)) best = found;
  }
  return best;
}

/**
 * Backfill cases saved under BACKFILL on another sheet (a different list's) who are booked on this
 * list now, with the pictures on their rows. Without them such a patient starts again from the run
 * sheet: the lens and IOL report you prepped stay behind on the other list's sheet. Returned as rows
 * to add after the list's own, under a BACKFILL row so the merge reads them as backfill cases.
 */
export function backfillBookedHere(sheets: SheetData[], session: Session, layout: Layout, found: FoundRows): { rows: string[][]; pictures: ReportImage[][] } {
  const key = keyColumn(layout);
  const listMrns = new Set(session.patients.map((p) => normaliseMrn(p.mrn)));
  const taken = new Set(found.rows.map((cells) => key.read(cells[key.index] ?? '')));
  const rows: string[][] = [];
  const pictures: ReportImage[][] = [];
  for (const sheet of sheets) {
    const other = findInSheet(sheet, session, layout);
    if (!other || (other.sheet === found.sheet && other.cell === found.cell)) continue;
    let under: Heading | null = null;
    other.rows.forEach((cells, i) => {
      if (isEmptyRow(cells)) return;
      const heading = headingOf(cells);
      if (heading) {
        under = heading;
        return;
      }
      const mrn = key.read(cells[key.index] ?? '');
      if (under !== 'backfill' || !listMrns.has(mrn) || taken.has(mrn)) return;
      taken.add(mrn);
      rows.push(cells);
      pictures.push(other.pictures[i] ?? []);
    });
  }
  if (rows.length === 0) return { rows: [], pictures: [] };
  const label = Array.from({ length: layout.columns.length }, () => '');
  label[0] = BACKFILL_LABEL;
  return { rows: [label, ...rows], pictures: [[], ...pictures] };
}

/** Your rows for this list on one sheet, or null if none of its patients are there. */
export function findInSheet(sheet: SheetData, session: Session, layout: Layout): FoundRows | null {
  const key = keyColumn(layout);
  const width = layout.columns.length;
  const listMrns = new Set(session.patients.map((p) => normaliseMrn(p.mrn)));
  const preferred = columnIndex(layout.pasteStart || 'B5');
  const widest = Math.max(0, ...sheet.rows.map((r) => r.length));
  // Your paste column first, then the others in case the sheet starts somewhere else.
  const starts = [preferred, ...Array.from({ length: Math.min(widest, 12) }, (_, i) => i).filter((i) => i !== preferred)];
  let best: FoundRows | null = null;
  for (const start of starts) {
    const isPatient = sheet.rows.map((r) => key.isPatient(r, start));
    const first = isPatient.indexOf(true);
    if (first === -1) continue;
    const last = isPatient.lastIndexOf(true);
    const keys = sheet.rows.map((r) => key.read(r[start + key.index] ?? ''));
    let matches = 0;
    let others = 0;
    for (let i = first; i <= last; i++) {
      if (!isPatient[i]) continue;
      if (listMrns.has(keys[i])) matches++;
      else others++;
    }
    const found: FoundRows = {
      sheet: sheet.name,
      rows: sheet.rows.slice(first, last + 1).map((r) => Array.from({ length: width }, (_, i) => r[start + i] ?? '')),
      cell: `${columnName(start)}${first + 1}`,
      matches,
      others,
      pictures: blockPictures(sheet, first, start, last - first + 1),
    };
    if (fit(found) > fit(best)) best = found;
  }
  return best;
}

export function mergePrepped(
  pasted: string[][],
  session: Session,
  allSessions: Session[],
  layout: Layout,
  describe: (session: Session) => string,
  /** Pictures on each pasted row (from your Excel file); pasted text has none. */
  pictures: ReportImage[][] = [],
): MergeResult {
  const width = layout.columns.length;
  const key = keyColumn(layout);
  const listMrns = new Set(session.patients.map((p) => normaliseMrn(p.mrn)));
  const elsewhere = new Map<string, Session>();
  for (const other of allSessions) {
    if (other.id === session.id) continue;
    for (const p of other.patients) if (!elsewhere.has(normaliseMrn(p.mrn))) elsewhere.set(normaliseMrn(p.mrn), other);
  }

  // If an extra column was copied on the left (e.g. column A's row numbers), skip it.
  const longest = Math.max(0, ...pasted.map((r) => r.length));
  let offset = 0;
  let bestMatches = -1;
  for (let o = 0; o <= Math.min(3, Math.max(0, longest - width)); o++) {
    const matches = pasted.filter((r) => listMrns.has(key.read(r[o + key.index] ?? ''))).length;
    if (matches > bestMatches) {
      offset = o;
      bestMatches = matches;
    }
  }

  const headings = layout.columns.map((c) => c.heading.trim().toLowerCase());
  const waiting = new Map<string, Patient[]>();
  for (const p of session.patients) {
    const mrn = normaliseMrn(p.mrn);
    waiting.set(mrn, [...(waiting.get(mrn) ?? []), p]);
  }

  const matched = new Map<Patient, { cells: string[]; oldPos: number; under: Heading | null; reports?: ReportImage[] }>();
  const cancelled: GridRow[] = [];
  const backfill: GridRow[] = [];
  let under: Heading | null = null;
  let position = 0;
  let padTo = 0;

  for (const [at, raw] of pasted.entries()) {
    const reports = pictures[at]?.length ? [...pictures[at]] : undefined;
    const cells = Array.from({ length: width }, (_, i) => raw[offset + i] ?? '');
    if (cells.some(Boolean) && cells.every((c, i) => c.trim().toLowerCase() === headings[i])) continue;
    padTo += 1;
    if (isEmptyRow(cells)) continue;
    const heading = headingOf(cells);
    if (heading) {
      under = heading;
      continue;
    }
    const mrn = key.read(cells[key.index]);
    const patient = waiting.get(mrn)?.shift();
    if (!under) position += 1;
    if (patient) {
      matched.set(patient, { cells, oldPos: position, under, reports });
      continue;
    }
    // A backfill case still not on the run sheet stays one.
    if (under === 'backfill') {
      backfill.push({ patient: null, id: `backfill:${session.id}:${at}`, cells, included: true, status: 'sheet', backfill: true, changes: {}, reports });
      continue;
    }
    const now = elsewhere.get(mrn);
    cancelled.push({
      patient: null,
      cells,
      included: true,
      status: 'cancelled',
      cancelledByYou: under === 'cancelledByYou' || undefined,
      changes: {},
      note: now ? `Now on ${describe(now)}` : under === 'cancelledByYou' ? 'Cancelled by you' : undefined,
      reports,
    });
  }

  if (matched.size === 0 && cancelled.length + backfill.length > 0) {
    throw new MergeError(
      `None of the pasted patients are on this list (${describe(session)}). Check you picked the right list and copied the rows from your sheet.`,
    );
  }
  if (matched.size === 0) throw new MergeError('No patient rows found in what you pasted.');

  // Patients you cancelled stay cancelled while the run sheet still has them.
  const stillCancelled: GridRow[] = [];
  const rows: GridRow[] = session.patients.flatMap((patient): GridRow[] => {
    const prepped = matched.get(patient);
    if (!prepped) {
      return [{ patient, cells: buildRow(patient, layout), included: true, status: 'new', changes: {} }];
    }
    if (prepped.under === 'cancelledByYou') {
      stillCancelled.push({ patient, cells: prepped.cells, included: true, status: 'cancelled', cancelledByYou: true, statusBefore: 'kept', changes: {}, note: 'Cancelled by you (still on the run sheet)', reports: prepped.reports });
      return [];
    }
    const changes: Record<number, string> = {};
    layout.columns.forEach((column, i) => {
      if (column.source === 'blank') return;
      const latest = cellValue(patient, column.source);
      if (latest.trim() && !squash(prepped.cells[i]).includes(squash(latest))) changes[i] = latest;
    });
    return [{
      patient,
      cells: prepped.cells,
      included: true,
      status: 'kept',
      reinstated: prepped.under === 'cancelled' || undefined,
      fromBackfill: prepped.under === 'backfill' || undefined,
      changes,
      reports: prepped.reports,
    }];
  });

  // Patients outside the longest run still in their old order are the ones that moved.
  const kept = rows.filter((r) => r.status === 'kept' && !r.reinstated && !r.fromBackfill);
  const oldOrder = kept.map((r) => matched.get(r.patient!)!.oldPos);
  const stayed = inEveryLongestRun(oldOrder);
  kept.forEach((r, i) => {
    if (!stayed.has(i)) r.movedFrom = oldOrder[i];
  });

  return {
    rows: [...rows, ...backfill, ...cancelled, ...stillCancelled],
    padTo,
    summary: {
      kept: rows.filter((r) => r.status === 'kept').length,
      added: rows.filter((r) => r.status === 'new').length,
      cancelled: cancelled.length,
      moved: kept.filter((r) => r.movedFrom !== undefined).length,
      changed: rows.filter((r) => Object.keys(r.changes).length > 0).length,
    },
  };
}

/**
 * The rows to paste back over your sheet: the list, then the ticked backfill cases and cancelled
 * patients each under a label row, then blank rows to clear anything left over from the old, longer block.
 */
export function copyBlock(rows: GridRow[], layout: Layout, padTo = 0): string[][] {
  const width = layout.columns.length;
  const blank = () => Array.from({ length: width }, () => '');
  const labels: Record<Label, [string, string]> = {
    backfill: [BACKFILL_LABEL, BACKFILL_NOTE],
    cancelled: [CANCELLED_LABEL, CANCELLED_NOTE],
    cancelledByYou: [CANCELLED_LABEL, CANCELLED_BY_YOU_NOTE],
  };
  return blockOrder(rows, padTo).map((r) => {
    if (r === 'blank') return blank();
    if (typeof r === 'string') {
      const label = blank();
      label[0] = labels[r][0];
      let noteAt = layout.columns.findIndex((c) => c.source === 'field:patient' || c.source === 'field:mrn');
      if (noteAt <= 0) noteAt = width > 1 ? 1 : -1;
      if (noteAt > 0) label[noteAt] = labels[r][1];
      return label;
    }
    return r.cells;
  });
}

/** The pictures for each row of copyBlock's rows (e.g. IOL reports), to save on those rows. */
export function copyPictures(rows: GridRow[], padTo = 0): ReportImage[][] {
  return blockOrder(rows, padTo).map((r) => (typeof r === 'string' ? [] : [...(r.reports ?? [])]));
}

type Label = 'backfill' | 'cancelled' | 'cancelledByYou';

/** The block's rows in order: the list, then the ticked backfill and cancelled patients each under a label row, then blanks. */
function blockOrder(rows: GridRow[], padTo: number): (GridRow | 'blank' | Label)[] {
  const ticked = rows.filter((r) => r.included);
  const out: (GridRow | 'blank' | Label)[] = ticked.filter((r) => sectionOf(r) === 'main');
  const parts: [Label, GridRow[]][] = [
    ['backfill', ticked.filter((r) => sectionOf(r) === 'backfill')],
    ['cancelled', ticked.filter((r) => r.status === 'cancelled' && !r.cancelledByYou)],
    ['cancelledByYou', ticked.filter((r) => r.status === 'cancelled' && r.cancelledByYou)],
  ];
  for (const [label, part] of parts) if (part.length) out.push('blank', label, ...part);
  while (out.length < padTo) out.push('blank');
  return out;
}

/**
 * Keeps each patient's IOL reports when their rows are rebuilt (e.g. updated from rows pasted from
 * your sheet, which carry no pictures): matched by booking, or else by MRN.
 */
export function keepReports(rows: GridRow[], before: GridRow[], layout: Layout): void {
  const byPatient = new Map<Patient, ReportImage[]>();
  const byKey = new Map<string, ReportImage[][]>();
  let key: KeyColumn | null = null;
  try {
    key = keyColumn(layout);
  } catch {
    key = null;
  }
  const keyOf = (r: GridRow) => (key ? key.read(r.cells[key.index] ?? '') : '');
  for (const r of before) {
    if (!r.reports?.length) continue;
    if (r.patient) byPatient.set(r.patient, r.reports);
    const k = keyOf(r);
    if (k) byKey.set(k, [...(byKey.get(k) ?? []), r.reports]);
  }
  for (const r of rows) {
    if (r.reports?.length) continue;
    const reports = (r.patient && byPatient.get(r.patient)) || byKey.get(keyOf(r))?.shift();
    if (reports) r.reports = reports;
  }
  // A patient you'd unlocked stays unlocked (everyone else starts locked).
  const unlocked = new Set(before.filter((r) => r.unlocked).map((r) => r.patient ?? keyOf(r)));
  for (const r of rows) if ((r.patient && unlocked.has(r.patient)) || unlocked.has(keyOf(r))) r.unlocked = true;
}

function isEmptyRow(row: string[]): boolean {
  return row.every((cell) => !cell.trim());
}

function squash(text: string): string {
  return text.toLowerCase().replace(/\s+/g, ' ').trim();
}

/**
 * Patients who certainly kept their place: those in every longest run still in the old order.
 * When two swap, neither is certain, so both show as moved; when one jumps, only that one does.
 */
function inEveryLongestRun(values: number[]): Set<number> {
  const n = values.length;
  const ending = values.map(() => 1);
  const starting = values.map(() => 1);
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < i; j++) if (values[j] < values[i]) ending[i] = Math.max(ending[i], ending[j] + 1);
  }
  for (let i = n - 1; i >= 0; i--) {
    for (let j = i + 1; j < n; j++) if (values[j] > values[i]) starting[i] = Math.max(starting[i], starting[j] + 1);
  }
  const longest = Math.max(0, ...ending);
  const onSome = values.map((_, i) => ending[i] + starting[i] - 1 === longest);
  const atStep = new Map<number, number>();
  values.forEach((_, i) => {
    if (onSome[i]) atStep.set(ending[i], (atStep.get(ending[i]) ?? 0) + 1);
  });
  return new Set(values.map((_, i) => i).filter((i) => onSome[i] && atStep.get(ending[i]) === 1));
}

/** Every patient is locked against changes until unlocked (cancelled ones have nothing to lock). */
export function isLocked(r: GridRow): boolean {
  return r.status !== 'cancelled' && !r.unlocked;
}
