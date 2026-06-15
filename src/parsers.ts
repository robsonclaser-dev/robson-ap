/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import * as XLSX from 'xlsx';
import { Project, SubProject, ProjectItem } from './types';

// Unique ID generator
export function uid(): string {
  return Math.random().toString(36).substring(2, 11);
}

// Global typing for window PDF.js
declare global {
  interface Window {
    pdfjsLib?: any;
  }
}

// Function to load PDF.js dynamically
export async function loadPDFjs(logFn: (msg: string, type?: string) => void): Promise<any> {
  if (window.pdfjsLib) return window.pdfjsLib;
  
  logFn('Carregando PDF.js (Engine de Leitura de Relatórios)...', 'info');
  return new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
    script.onload = () => {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
      logFn('PDF.js carregado com sucesso!', 'ok');
      resolve(window.pdfjsLib);
    };
    script.onerror = (e) => {
      logFn('Falha ao carregar motor PDF.js.', 'err');
      reject(e);
    };
    document.head.appendChild(script);
  });
}

function findCol(headers: string[], keywords: string[]): number {
  for (const kw of keywords) {
    const idx = headers.findIndex((h) => h.includes(kw));
    if (idx >= 0) return idx;
  }
  return -1;
}

function getCellVal(row: any[], idx: number): string {
  return idx >= 0 && row[idx] !== undefined && row[idx] !== null ? String(row[idx]).trim() : '';
}

// -------------------------------------------------------------
// PARSER NG — T35 (Excel)
// -------------------------------------------------------------
export async function parseNGExcel(
  file: File,
  selectedSheets: string[],
  logFn: (msg: string, type?: string) => void
): Promise<SubProject[]> {
  const buf = await file.arrayBuffer();
  // Read workbook lightly without formulas or styles
  const wb = XLSX.read(buf, {
    type: 'array',
    raw: true,
    cellFormula: false,
    cellHTML: false,
    cellNF: false,
    cellStyles: false,
    sheetStubs: false,
  });

  const allSubProjects: SubProject[] = [];

  for (const aba of selectedSheets) {
    const ws = wb.Sheets[aba];
    if (!ws) continue;

    const ref = ws['!ref'] || 'A1:Z100';
    const range = XLSX.utils.decode_range(ref);
    // Limit row scan to avoid browser memory lockups
    range.e.r = Math.min(range.e.r, 1999);
    range.e.c = Math.min(range.e.c, 29); // columns A-AD

    const rows: any[][] = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', range }) as any[][];
    if (!rows || rows.length < 3) continue;

    // Detect header row by scanning first 25 rows
    let hdrRow = -1;
    for (let i = 0; i < Math.min(25, rows.length); i++) {
      const r = rows[i].map((cell) => String(cell || '').toUpperCase());
      if (r.some((c) => c.includes('REQ') || c.includes('QTD') || c.includes('DESCRI') || c.includes('POS'))) {
        hdrRow = i;
        break;
      }
    }

    if (hdrRow < 0) {
      logFn(`Aba ${aba}: cabeçalho de itens não encontrado. Pulando aba.`, 'warn');
      continue;
    }

    const headers = rows[hdrRow].map((c) => String(c || '').toUpperCase().trim());
    logFn(`Aba ${aba} — Colunas detectadas: ${headers.filter(Boolean).join(' | ')}`);

    const colIdx = {
      req: findCol(headers, ['REQ']),
      po: findCol(headers, ['PO', 'OP', 'CP', 'P.O']),
      des: findCol(headers, ['DES', 'ITEM', 'POS', 'POSI']),
      pos: findCol(headers, ['POS', 'POSI', 'POSIÇÃO', 'POSICAO']),
      qtd: findCol(headers, ['QTD', 'QUANT', 'QUANTIDADE']),
      desc: findCol(headers, ['DESCRI', 'DESC', 'PROFILE', 'PLATE']),
      nr: findCol(headers, ['N.R', 'NR', 'N.R.', 'NORMA']),
      desenho: findCol(headers, ['DESEN', 'DRAW', 'DWG', 'N.R', 'NR']),
      mat: findCol(headers, ['MATER', 'MAT.', 'A-572', 'ASTM', 'MATERIAL']),
      dim: findCol(headers, ['DIM', 'DIMEN', 'ESPESS', 'SIZE']),
      os: findCol(headers, ['O.S', 'OS ', 'ORDER']),
    };

    if (colIdx.pos >= 0) colIdx.des = colIdx.pos;

    // Direct fallback if column auto-detection yielded nothing for crucial fields
    if (colIdx.qtd < 0 || colIdx.desc < 0) {
      const sample = rows.slice(hdrRow + 1, hdrRow + 10);
      for (let c = 0; c < (rows[hdrRow]?.length || 10); c++) {
        const vals = sample.map((r) => String(r[c] || '').trim()).filter(Boolean);
        const nums = vals.filter((v) => /^\d+$/.test(v) && parseInt(v, 10) < 10000);
        if (colIdx.qtd < 0 && nums.length >= vals.length * 0.6 && c > 1) {
          colIdx.qtd = c;
        }
        const longText = vals.filter((v) => v.length > 5 && isNaN(Number(v)));
        if (colIdx.desc < 0 && longText.length >= vals.length * 0.5 && c > colIdx.qtd) {
          colIdx.desc = c;
        }
      }
    }

    let subprojetos: SubProject[] = [];
    let currentSub: SubProject | null = null;

    for (let i = hdrRow + 1; i < rows.length; i++) {
      const r = rows[i];
      if (!r || r.length === 0) continue;

      const allCells = r.map((c) => {
        const v = String(c !== undefined && c !== null ? c : '').trim();
        // Correct science/engineering format notations from excel
        if (/^\d[\d,\.]+E[+\-]\d+$/i.test(v)) {
          const parsedSci = parseFloat(v.replace(',', '.'));
          return isNaN(parsedSci) ? v : String(Math.round(parsedSci));
        }
        return v;
      });

      const filled = allCells.filter(Boolean);
      if (filled.length === 0) continue;

      // ── IGNORA LINHAS DE CANCELAMENTO / EXCLUSÃO (Marcadas com X) ──
      const firstThree = allCells.slice(0, 3);
      if (firstThree.some((v) => /^[xX]{1,2}$/.test(v) || v === '✗' || v === '×')) {
        logFn(`Linha ${i + 1} em "${aba}" ignorada por marcação "X" (Peça Cancelada).`, 'warn');
        continue;
      }

      // ── DETECTA SEPARADOR DE SUBPROJETO ──
      const qtdVal = colIdx.qtd >= 0 ? allCells[colIdx.qtd] : '';
      const descVal = colIdx.desc >= 0 ? allCells[colIdx.desc] : '';
      const qtdNum = parseInt(qtdVal.replace(/[^0-9]/g, ''), 10);

      const subNrE = filled.find((v) => /^E-\d+(-[A-Z])?$/i.test(v));
      const subNrCel7 = filled.find((v) => /^\d{7}$/.test(v));
      const subNrHifen = filled.find((v) => /^\d{6,}-\d+$/.test(v));
      const subNr6 = filled.find((v) => /^\d{6}$/.test(v));
      const subNrAny = subNrE || subNrCel7 || subNrHifen || subNr6;

      const subNomeCel = filled.find((v) =>
        v.length > 3 &&
        !/^[\d,\.]+([Ee][+\-]\d+)?$/.test(v) &&
        !/^E-\d/i.test(v) &&
        !['OK', '--', '-', 'X', 'XX'].includes(v.toUpperCase())
      );

      const isEtipoSeparator = !!subNrE;
      const isNumSeparator = filled.length <= 5 && (isNaN(qtdNum) || qtdNum === 0) && !!(subNrCel7 || subNrHifen || subNr6);
      const isSeparator = isEtipoSeparator || isNumSeparator;

      if (isSeparator) {
        let nomeCompleto = '';
        if (subNrE) {
          nomeCompleto = subNrE + (subNomeCel && subNomeCel !== subNrE ? ' — ' + subNomeCel : '');
        } else if (subNomeCel && subNrAny) {
          nomeCompleto = subNomeCel + ' — ' + subNrAny;
        } else if (subNrCel7) {
          nomeCompleto = 'OS ' + subNrCel7;
        } else if (subNomeCel) {
          nomeCompleto = subNomeCel;
        } else {
          nomeCompleto = 'GRUPO ' + (subprojetos.length + 1);
        }

        currentSub = { id: uid(), nome: nomeCompleto, nr: subNrAny || '', items: [] };
        subprojetos.push(currentSub);
        logFn(`  ✦ Novo Subgrupo Detectado: ${nomeCompleto}`);
        continue;
      }

      // ── INSERE ITEM NORMAL ──
      const qtd = isNaN(qtdNum) || qtdNum === 0 ? 1 : qtdNum;
      const descricao = descVal || filled.find((v) => v.length > 3 && !/^[\d\.,\/\s"x]+$/.test(v) && !/^E-\d/i.test(v)) || '';
      if (!descricao) continue;

      // Filter total lines or blank calculations
      if (/^(total|sub[\s-]?total|soma|sum)/i.test(descricao)) continue;
      if (/^\d+$/.test(descricao.replace(/[\s,\.]/g, ''))) continue;

      const posVal = colIdx.des >= 0 ? allCells[colIdx.des] : (allCells[2] || '');
      const posNum = parseInt(posVal.replace(/[^0-9]/g, ''), 10) || 0;

      const item: ProjectItem = {
        id: uid(),
        req: getCellVal(r, colIdx.req),
        po: getCellVal(r, colIdx.po) || allCells[1] || '',
        pos: posVal,
        des: posVal,
        qtd,
        descricao,
        desenho: getCellVal(r, colIdx.desenho) || getCellVal(r, colIdx.nr) || '',
        nr: getCellVal(r, colIdx.nr),
        material: getCellVal(r, colIdx.mat),
        dimensao: getCellVal(r, colIdx.dim),
        os: getCellVal(r, colIdx.os),
        nfs: [],
        qtdRecebida: 0,
        status: 'PEND',
      };

      if (!currentSub) {
        currentSub = { id: uid(), nome: aba, nr: '', items: [] };
        subprojetos.push(currentSub);
      } else if (posNum === 1 && currentSub.items.length > 2 && subprojetos.length === 1 && subprojetos[0].nr === '') {
        const grupoNum = subprojetos.length + 1;
        const novoNome = `${aba} — GRUPO ${grupoNum}`;
        currentSub = { id: uid(), nome: novoNome, nr: '', items: [] };
        subprojetos.push(currentSub);
        logFn(`  Auto-split: Gerado "${novoNome}" (POS reiniciou em 1)`);
      }
      currentSub.items.push(item);
    }

    allSubProjects.push(...subprojetos);
  }

  return allSubProjects;
}

// -------------------------------------------------------------
// PARSER DEDINI — PDF KORP
// -------------------------------------------------------------
export async function parseDEDINIPDF(
  file: File,
  projectName: string,
  logFn: (msg: string, type?: string) => void
): Promise<SubProject[]> {
  const pdfjs = await loadPDFjs(logFn);
  const buf = await file.arrayBuffer();
  const pdf = await pdfjs.getDocument({ data: buf }).promise;
  logFn(`Leitura de PDF concluída. Total de páginas: ${pdf.numPages}`, 'ok');

  const linesY: { y: number; tokens: { x: number; t: string }[] }[] = [];

  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const byY: { [key: number]: { x: number; t: string }[] } = {};

    for (const item of tc.items) {
      if (!item.str.trim()) continue;
      const y = Math.round(item.transform[5]);
      const x = Math.round(item.transform[4]);
      if (!byY[y]) byY[y] = [];
      byY[y].push({ x, t: item.str.trim() });
    }

    const ys = Object.keys(byY).map(Number).sort((a, b) => b - a);
    for (const y of ys) {
      linesY.push({ y, tokens: byY[y].sort((a, b) => a.x - b.x) });
    }
  }

  const subprojetos: SubProject[] = [];
  let currentSub: SubProject | null = null;

  const reCodBase = /^\d{7,10}$/; // 6000108145
  const reCodFilho = /^\d{7,10}[\/\-]\w+$/; // 6000108145/A

  const reIgnorar = /^(relatório|planejada|dedini|korp|prd|data\s*emissão|projeto:|cliente:|nível|pos\b|exp\b|gera\b|item\b|descri|rev\.|qtde|udm|página|page|nível)/i;

  for (const itemLine of linesY) {
    const rawText = itemLine.tokens.map((t) => t.t).join(' ').trim();
    if (!rawText || rawText.length < 3) continue;
    if (reIgnorar.test(rawText)) continue;
    if (/^\d+\s*\/\s*\d+\s*$/.test(rawText)) continue; // page indicator

    const tokens = itemLine.tokens.map((t) => t.t.trim()).filter(Boolean);

    let codIdx = -1;
    let codigo = '';
    for (let i = 0; i < tokens.length; i++) {
      if (reCodBase.test(tokens[i]) || reCodFilho.test(tokens[i])) {
        codIdx = i;
        codigo = tokens[i];
        break;
      }
    }
    if (!codigo) continue;

    let qtdFinal = 0;
    for (let i = tokens.length - 1; i > codIdx; i--) {
      const n = parseInt(tokens[i], 10);
      if (/^\d{1,5}$/.test(tokens[i]) && n > 0 && n <= 99999) {
        qtdFinal = n;
        break;
      }
    }
    if (qtdFinal === 0) continue;

    const afterCod = tokens.slice(codIdx + 1);
    const descTokens: string[] = [];
    for (const t of afterCod) {
      if (/^\d{2}$/.test(t) && ['00', '01', '02'].includes(t)) break; // Rev column
      if (/^(PC|KG|M2?|CJ|UN|PÇ)$/.test(t)) break; // UDM types
      descTokens.push(t);
    }

    while (descTokens.length && /^[\d,\.]+$/.test(descTokens[descTokens.length - 1])) {
      descTokens.pop();
    }
    const descricao = descTokens.join(' ').trim();
    if (!descricao) continue;

    if (reCodBase.test(codigo)) {
      // Line is a parent blueprint/assembly
      const nomeGroup = descricao.substring(0, 75);
      currentSub = { id: uid(), nome: nomeGroup, nr: codigo, items: [] };
      subprojetos.push(currentSub);
      logFn(`  ✦ Novo Subprojeto (KORP): ${nomeGroup} [${codigo}]`);
    } else {
      // Single piece/component item inside assembly
      if (!currentSub) {
        currentSub = { id: uid(), nome: projectName, nr: '', items: [] };
        subprojetos.push(currentSub);
      }
      currentSub.items.push({
        id: uid(),
        req: codigo,
        po: codigo,
        pos: '',
        des: '',
        qtd: qtdFinal,
        descricao,
        desenho: '',
        nr: '',
        material: '',
        dimensao: '',
        os: '',
        nfs: [],
        qtdRecebida: 0,
        status: 'PEND',
      });
    }
  }

  return subprojetos.filter((s) => s.items.length > 0);
}

// -------------------------------------------------------------
// PARSER HYDROCON — PDF Direct
// -------------------------------------------------------------
export async function parseHYDROCONPDF(
  file: File,
  projectName: string,
  logFn: (msg: string, type?: string) => void
): Promise<SubProject[]> {
  const pdfjs = await loadPDFjs(logFn);
  const buf = await file.arrayBuffer();
  const pdf = await pdfjs.getDocument({ data: buf }).promise;
  logFn(`Sincronização de PDF concluída. Páginas: ${pdf.numPages}`, 'ok');

  const linesText: string[] = [];

  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const byY: { [key: number]: { x: number; t: string }[] } = {};

    for (const item of tc.items) {
      const y = Math.round(item.transform[5]);
      if (!byY[y]) byY[y] = [];
      byY[y].push({ x: item.transform[4], t: item.str.trim() });
    }

    const ys = Object.keys(byY).map(Number).sort((a, b) => b - a);
    for (const y of ys) {
      const tokens = byY[y].sort((a, b) => a.x - b.x).map((i) => i.t).filter(Boolean);
      if (tokens.length) {
        linesText.push(tokens.join('\t'));
      }
    }
  }

  const subprojetos: SubProject[] = [];
  let currentSub: SubProject | null = null;

  for (const rowText of linesText) {
    const cols = rowText.split('\t').map((c) => c.trim()).filter(Boolean);
    if (!cols.length) continue;
    const raw = cols.join(' ');

    if (/^(página|page|data|date|rev|HYDROCON|HIDROCON|REQ|O\.S|OS\b)/i.test(raw)) continue;
    if (/^\d+\s*\/\s*\d+$/.test(raw)) continue;

    const mE = raw.match(/\b(E-\d+[A-Z]?(?:-[A-Z])?)\b/i);
    if (mE && cols.length <= 4) {
      const nr = mE[1].toUpperCase();
      currentSub = { id: uid(), nome: nr, nr, items: [] };
      subprojetos.push(currentSub);
      logFn(`  ✦ Novo Romaneio Físico: ${nr}`);
      continue;
    }

    let qtd = 0;
    for (const c of cols) {
      const n = parseInt(c, 10);
      if (/^\d{1,4}$/.test(c) && n > 0 && n < 9999) {
        qtd = n;
        break;
      }
    }
    if (!qtd) continue;

    const matRe = /^(A-\d+|SAE\s*\d+|ASTM|VER\s*DES)/i;
    const dimRe = /^\d[\d,\.\/\"x\s]+$/i;
    const descToken = cols.find((c) => c.length > 3 && !/^\d+$/.test(c) && !matRe.test(c) && !dimRe.test(c)) || '';
    if (!descToken) continue;

    const matToken = cols.find((c) => matRe.test(c)) || '';
    const dimToken = cols.filter((c) => dimRe.test(c) && c !== String(qtd)).join(' ');

    if (!currentSub) {
      currentSub = { id: uid(), nome: projectName, nr: '', items: [] };
      subprojetos.push(currentSub);
    }

    currentSub.items.push({
      id: uid(),
      req: '',
      po: cols[0] || '',
      pos: cols[1] || '',
      des: cols[1] || '',
      qtd,
      descricao: descToken,
      nr: '',
      material: matToken,
      dimensao: dimToken,
      os: '',
      nfs: [],
      qtdRecebida: 0,
      status: 'PEND',
    });
  }

  return subprojetos.filter((s) => s.items.length > 0);
}
