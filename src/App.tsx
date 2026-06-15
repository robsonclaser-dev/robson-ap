/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import 'jspdf-autotable';
import { motion, AnimatePresence } from 'motion/react';
import {
  FileSpreadsheet,
  Download,
  Upload,
  Printer,
  Trash2,
  Plus,
  X,
  Search,
  Check,
  AlertTriangle,
  Info,
  ChevronRight,
  Eye,
  RefreshCw,
  FolderOpen
} from 'lucide-react';

import { Project, SubProject, ProjectItem, NF } from './types';
import { uid, parseNGExcel, parseDEDINIPDF, parseHYDROCONPDF } from './parsers';

const STORAGE_KEY = 'projetos_2t_unificado_v1_react';

function migrateOldDataToNewSchema(rawData: any): Project[] {
  if (!rawData) return [];
  
  let projectsList: any[] = [];
  if (Array.isArray(rawData)) {
    projectsList = rawData;
  } else if (rawData && typeof rawData === 'object') {
    if (Array.isArray(rawData.projetos)) {
      projectsList = rawData.projetos;
    } else if (Array.isArray(rawData.projects)) {
      projectsList = rawData.projects;
    }
  }

  return projectsList.map((p: any) => {
    // If it's already a modern Project:
    if (p.subprojetos && Array.isArray(p.subprojetos)) {
      return {
        id: String(p.id || uid()),
        cliente: p.cliente || 'NG',
        nome: p.nome || 'S/NOME',
        os: String(p.os || ''),
        subprojetos: p.subprojetos.map((sp: any) => ({
          id: String(sp.id || uid()),
          nome: sp.nome || 'S/NOME',
          nr: String(sp.nr || ''),
          items: (sp.items || []).map((item: any) => ({
            id: String(item.id || uid()),
            req: item.req || '',
            po: item.po || '',
            pos: item.pos || '',
            des: item.des || '',
            qtd: typeof item.qtd === 'number' ? item.qtd : 1,
            descricao: item.descricao || '',
            desenho: item.desenho || '',
            nr: item.nr || '',
            material: item.material || '',
            dimensao: item.dimensao || '',
            os: String(item.os || p.os || ''),
            nfs: Array.isArray(item.nfs) ? item.nfs.map((nf: any) => ({
              id: String(nf.id || uid()),
              numero: String(nf.numero || ''),
              qtd: typeof nf.qtd === 'number' ? nf.qtd : 0,
              data: nf.data || '',
              obs: nf.obs || ''
            })) : [],
            qtdRecebida: typeof item.qtdRecebida === 'number' ? item.qtdRecebida : 0,
            status: item.status || 'PEND'
          }))
        }))
      };
    }

    // If it is from the old legacy HTML format (projects -> drawings -> pieces):
    const subprojetos: SubProject[] = [];
    const drawings = p.drawings || [];
    for (const d of drawings) {
      const items: ProjectItem[] = [];
      const pieces = d.pieces || [];
      for (const piece of pieces) {
        const pieceId = String(piece.id || uid());
        const desc = piece.name || 'Sem Descrição';
        const mat = piece.material || '';
        const dim = piece.measure || '';
        const drawingName = d.name || '';
        
        let qty = 1;
        const m = desc.match(/^(\d+)\s*-\s*(.*)/);
        let cleanedDesc = desc;
        if (m) {
          qty = parseInt(m[1], 10) || 1;
          cleanedDesc = m[2];
        }

        const piecesNfs: NF[] = [];
        let qtdRecebida = 0;
        if (piece.received) {
          qtdRecebida = qty;
          piecesNfs.push({
            id: uid(),
            numero: String(piece.nf || 'S/NF'),
            qtd: qty,
            data: piece.receivedDate || '',
            obs: piece.semNF ? 'Lançado sem NF' : ''
          });
        }

        items.push({
          id: pieceId,
          req: '',
          po: p.orderNumber || '',
          pos: piece.position || '',
          des: piece.position || '',
          qtd: qty,
          descricao: cleanedDesc,
          desenho: drawingName,
          nr: drawingName,
          material: mat,
          dimensao: dim,
          os: String(p.os || ''),
          nfs: piecesNfs,
          qtdRecebida,
          status: piece.received ? 'OK' : 'PEND'
        });
      }

      subprojetos.push({
        id: String(d.id || uid()),
        nome: d.name || 'Desenho sem Nome',
        nr: d.name || '',
        items
      });
    }

    let cliente: 'NG' | 'DEDINI' | 'HYDROCON' = 'NG';
    const oldClient = String(p.client || '').toUpperCase();
    if (oldClient.includes('DEDINI')) {
      cliente = 'DEDINI';
    } else if (oldClient.includes('HYDROCON')) {
      cliente = 'HYDROCON';
    } else if (oldClient.includes('INPASA') || oldClient.includes('NG')) {
      cliente = 'NG';
    }

    return {
      id: String(p.id || uid()),
      cliente,
      nome: p.number || 'Projeto sem Nome',
      os: String(p.os || ''),
      subprojetos
    };
  });
}

export default function App() {
  // -------------------------------------------------------------
  // STATE MANAGEMENT
  // -------------------------------------------------------------
  const [projetos, setProjetos] = useState<Project[]>([]);
  const [currentClient, setCurrentClient] = useState<'NG' | 'DEDINI' | 'HYDROCON'>('NG');
  const [currentParser, setCurrentParser] = useState<'NG' | 'DEDINI' | 'HYDROCON'>('NG');
  const [currentProjectId, setCurrentProjectId] = useState<string | null>(null);
  const [filterText, setFilterText] = useState('');
  const [filterStatus, setFilterStatus] = useState<'ALL' | 'PEND' | 'PARCIAL' | 'SEMNF' | 'OK'>('ALL');
  
  // Folded subprojects map
  const [foldedSubs, setFoldedSubs] = useState<{ [subId: string]: boolean }>({});

  // Dynamic log list for importing progress
  const [importLogs, setImportLogs] = useState<{ msg: string; type?: string }[]>([]);
  const [showLogWindow, setShowLogWindow] = useState(false);

  // Active backups indicator info
  const [lastBackup, setLastBackup] = useState<string>('—');
  const [isAutoBackup, setIsAutoBackup] = useState(false);

  // Modals state
  const [modalNf, setModalNf] = useState<{
    isOpen: boolean;
    projectId: string;
    subId: string;
    itemId: string;
  } | null>(null);

  const [modalLote, setModalLote] = useState<{
    isOpen: boolean;
    projectId: string;
  } | null>(null);

  const [modalExportPdf, setModalExportPdf] = useState<boolean>(false);
  const [modalDel, setModalDel] = useState<string | null>(null); // holds project id to delete
  const [modalNfDetalhe, setModalNfDetalhe] = useState<{
    isOpen: boolean;
    nf: NF;
    projId: string;
    subId: string;
    itemId: string;
    itemDesc: string;
  } | null>(null);

  // Sheet picker modal for Excel imports
  const [sheetPicker, setSheetPicker] = useState<{
    isOpen: boolean;
    allSheets: string[];
    onSelect: (selected: string[]) => void;
  } | null>(null);

  // -------------------------------------------------------------
  // MODAL FIELDS
  // -------------------------------------------------------------
  const [nfNumero, setNfNumero] = useState('');
  const [nfQtd, setNfQtd] = useState<number>(0);
  const [nfData, setNfData] = useState('');
  const [nfObs, setNfObs] = useState('');

  // Lote Dialog internal state
  const [loteNfNumero, setLoteNfNumero] = useState('');
  const [loteNfData, setLoteNfData] = useState('');
  const [loteBusca, setLoteBusca] = useState('');
  const [loteSelection, setLoteSelection] = useState<{
    [itemId: string]: { selected: boolean; qtd: number; max: number };
  }>({});

  // Export PDF Dialog checkboxes list
  const [pdfSelectedProjects, setPdfSelectedProjects] = useState<string[]>([]);
  const [pdfFiltroStatus, setPdfFiltroStatus] = useState<'TODOS' | 'PEND' | 'OK'>('TODOS');
  const [pdfSearchText, setPdfSearchText] = useState('');

  // Ref to trigger file import input click safely
  const fileInputRef = useRef<HTMLInputElement>(null);
  const backupInputRef = useRef<HTMLInputElement>(null);

  // -------------------------------------------------------------
  // PERSISTENCE & INITIALIZATION
  // -------------------------------------------------------------
  useEffect(() => {
    try {
      const stored = localStorage.getItem(STORAGE_KEY);
      let loadedProjs: any[] = [];
      if (stored) {
        const parsed = JSON.parse(stored);
        if (parsed.projetos && Array.isArray(parsed.projetos)) {
          loadedProjs = parsed.projetos;
        } else if (parsed.projects && Array.isArray(parsed.projects)) {
          loadedProjs = parsed.projects;
        }
      }

      // Check legacy keys
      try {
        const oldNgProj = localStorage.getItem('ng_projects');
        if (oldNgProj && loadedProjs.length === 0) {
          const parsedOld = JSON.parse(oldNgProj);
          if (Array.isArray(parsedOld)) {
            loadedProjs = parsedOld;
          } else if (parsedOld && Array.isArray(parsedOld.projects)) {
            loadedProjs = parsedOld.projects;
          }
        }
      } catch (errOld) {
        console.error("Failed to check legacy elements", errOld);
      }

      if (loadedProjs.length > 0) {
        const migrated = migrateOldDataToNewSchema(loadedProjs);
        setProjetos(migrated);
        
        // Save back the clean schema representation
        localStorage.setItem(STORAGE_KEY, JSON.stringify({ projetos: migrated }));
      }
    } catch (e) {
      console.error("Local storage lookup failed", e);
    }
  }, []);

  const saveState = (updatedProjetos: Project[]) => {
    try {
      const migrated = migrateOldDataToNewSchema(updatedProjetos);
      setProjetos(migrated);
      localStorage.setItem(STORAGE_KEY, JSON.stringify({ projetos: migrated }));
    } catch (err) {
      console.error("Error writing database state to storage", err);
    }
  };

  // Auto-backup interval (every 30 minutes if there is data)
  useEffect(() => {
    const timer = setInterval(() => {
      if (projetos.length > 0) {
        exportBackupJson(true);
      }
    }, 30 * 60 * 1000);
    return () => clearInterval(timer);
  }, [projetos]);

  // -------------------------------------------------------------
  // LOG MANAGER helper
  // -------------------------------------------------------------
  const addLog = (msg: string, type?: string) => {
    setImportLogs((prev) => [...prev, { msg: `> ${msg}`, type }]);
    setShowLogWindow(true);
  };

  const clearLogs = () => {
    setImportLogs([]);
    setShowLogWindow(false);
  };

  // -------------------------------------------------------------
  // PARSER LAUNCHERS
  // -------------------------------------------------------------
  const handleClientSwitch = (client: 'NG' | 'DEDINI' | 'HYDROCON') => {
    setCurrentClient(client);
    setCurrentParser(client);
    setCurrentProjectId(null);
    setFilterText('');
    setFilterStatus('ALL');
  };

  const handleParserSwitch = (parser: 'NG' | 'DEDINI' | 'HYDROCON') => {
    setCurrentParser(parser);
  };

  const triggerImportClick = () => {
    if (fileInputRef.current) {
      fileInputRef.current.click();
    }
  };

  // Drag and Drop Zone functions
  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    const file = e.dataTransfer.files[0];
    if (file) {
      processImportedFile(file);
    }
  };

  const handleImportFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      processImportedFile(file);
    }
    e.target.value = '';
  };

  const processImportedFile = async (file: File) => {
    clearLogs();
    addLog(`Arquivo recebido: ${file.name}`);
    addLog(`Analisando via Parser: ${currentParser}`);

    const ext = file.name.split('.').pop()?.toLowerCase();

    try {
      if (currentParser === 'NG' && (ext === 'xlsx' || ext === 'xls')) {
        // Read full sheet list first to ask user for specific targets
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array', bookSheets: true });
        const ignorar = ['CAPA', 'RESUMO', 'ÍNDICE', 'INDICE', 'INDEX', 'SUMMARY', 'FOLHA', '2T SOLU'];
        const listToChoose = wb.SheetNames.filter(
          (sheet) => !ignorar.some((ign) => sheet.toUpperCase().includes(ign))
        );

        if (listToChoose.length === 0) {
          addLog('Nenhuma aba de dados detectada.', 'err');
          return;
        }

        // Trigger interactive sheet list modal picker
        setSheetPicker({
          isOpen: true,
          allSheets: listToChoose,
          onSelect: async (selected) => {
            setSheetPicker(null);
            if (selected.length === 0) {
              addLog('Importação cancelada pelo usuário.', 'warn');
              return;
            }
            try {
              addLog(`Processando abas do projeto: ${selected.join(', ')}`);
              const parsedSubprojetos = await parseNGExcel(file, selected, addLog);
              if (parsedSubprojetos.length > 0) {
                // Name project by the first chosen sheet
                upsertProjetoStore('NG', selected[0], '', parsedSubprojetos);
              } else {
                addLog('Nenhum subprojeto válido extraído das abas selecionadas.', 'err');
              }
            } catch (err: any) {
              addLog(`Falha ao converter planilha: ${err?.message || err}`, 'err');
            }
          },
        });
      } else if (currentParser === 'DEDINI' && ext === 'pdf') {
        const textProjName = prompt('Digite o código ou nome descritivo do projeto Dedini:', file.name.replace(/\.pdf$/i, '')) || file.name.replace(/\.pdf$/i, '');
        const parsedD = await parseDEDINIPDF(file, textProjName, addLog);
        if (parsedD.length > 0) {
          upsertProjetoStore('DEDINI', textProjName, '', parsedD);
        } else {
          addLog('Nenhum item válido pôde ser extraído do PDF da Dedini. Tente copiar e colar.', 'warn');
        }
      } else if (currentParser === 'HYDROCON' && ext === 'pdf') {
        const nameInput = prompt('Nome do projeto Hydrocon:', file.name.replace(/\.pdf$/i, '')) || file.name.replace(/\.pdf$/i, '');
        const parsedH = await parseHYDROCONPDF(file, nameInput, addLog);
        if (parsedH.length > 0) {
          upsertProjetoStore('HYDROCON', nameInput, '', parsedH);
        } else {
          addLog('Não foi possível ler os romaneios do PDF Hydrocon.', 'warn');
        }
      } else {
        addLog(`Formato do arquivo (.${ext}) é incompatível com o parser selecionado.`, 'err');
      }
    } catch (e: any) {
      addLog(`Erro inesperado durante processamento: ${e?.message || e}`, 'err');
    }
  };

  // -------------------------------------------------------------
  // UPSERT & PRESERVATION ALGORITHM (No Duplication / No false NFs)
  // -------------------------------------------------------------
  const upsertProjetoStore = (
    cliente: 'NG' | 'DEDINI' | 'HYDROCON',
    nome: string,
    os: string,
    subprojetos: SubProject[]
  ) => {
    const backupList = [...projetos];
    const existing = backupList.find((p) => p.cliente === cliente && p.nome === nome);

    if (existing) {
      addLog(`Projeto existente "${nome}" encontrado. Sincronizando e preservando dados de Nota Fiscal...`, 'warn');

      // 1-to-1 exact matching representation list
      const storedItems: {
        subNome: string;
        pos: string;
        descricao: string;
        qtd: number;
        nfs: NF[];
        qtdRecebida: number;
        status: 'OK' | 'PARCIAL' | 'PEND';
        used: boolean;
      }[] = [];

      existing.subprojetos.forEach((sub) => {
        sub.items.forEach((item) => {
          storedItems.push({
            subNome: sub.nome || '',
            pos: item.pos || item.des || '',
            descricao: item.descricao || '',
            qtd: Number(item.qtd) || 0,
            nfs: item.nfs || [],
            qtdRecebida: Number(item.qtdRecebida) || 0,
            status: item.status || 'PEND',
            used: false,
          });
        });
      });

      // Loop through newly imported rows and map state safely (no mapping multiple items to same NF)
      subprojetos.forEach((sub) => {
        sub.items.forEach((item) => {
          const pos = item.pos || item.des || '';
          const desc = item.descricao || '';
          const qtd = Number(item.qtd) || 0;

          let match = null;

          // Strategy 1: Match by Subproject name, POS, Description, Qty
          match = storedItems.find(
            (s) => !s.used && s.subNome === sub.nome && s.pos === pos && s.descricao === desc && s.qtd === qtd
          );

          // Strategy 2: Match within same Subproject by POS and Description (quantity changes)
          if (!match) {
            match = storedItems.find(
              (s) => !s.used && s.subNome === sub.nome && s.pos === pos && s.descricao === desc
            );
          }

          // Strategy 3: Match globally across different subprojects by POS, Description, Qty (reorganizations)
          if (!match) {
            match = storedItems.find(
              (s) => !s.used && s.pos === pos && s.descricao === desc && s.qtd === qtd
            );
          }

          // Strategy 4: Match globally by POS and Description
          if (!match) {
            match = storedItems.find((s) => !s.used && s.pos === pos && s.descricao === desc);
          }

          // Strategy 5: Match by Description and Qty
          if (!match) {
            match = storedItems.find((s) => !s.used && s.descricao === desc && s.qtd === qtd);
          }

          // Strategy 6: Match by Description only (fallback if sheet header/POS modified)
          if (!match) {
            match = storedItems.find((s) => !s.used && s.descricao === desc);
          }

          if (match) {
            match.used = true;
            item.nfs = match.nfs;
            const originalQtdRec = match.qtdRecebida;
            // recalculate sum of quantities strictly
            item.qtdRecebida = item.nfs.reduce((acc, nfVal) => acc + (Number(nfVal.qtd) || 0), 0);
            if (item.qtdRecebida === 0 && originalQtdRec > 0) {
              item.qtdRecebida = Math.min(originalQtdRec, item.qtd);
            }

            if (item.qtdRecebida >= item.qtd) {
              item.status = 'OK';
            } else if (item.qtdRecebida > 0) {
              item.status = 'PARCIAL';
            } else {
              item.status = 'PEND';
            }
          } else {
            // Unmatched rows stay blank
            item.nfs = [];
            item.qtdRecebida = 0;
            item.status = 'PEND';
          }
        });
      });

      existing.subprojetos = subprojetos;
      existing.os = os;
      addLog(`Sincronização concluída. Notas preservadas em 1 para 1 sem duplicações!`, 'ok');
    } else {
      // Create new fresh record
      const idNewProj = uid();
      const projRecord: Project = {
        id: idNewProj,
        cliente,
        nome,
        os,
        subprojetos,
      };
      backupList.push(projRecord);
      if (!currentProjectId) {
        setCurrentProjectId(idNewProj);
      }
      addLog(`Submetido novo projeto: "${nome}" com ${subprojetos.reduce((a, s) => a + s.items.length, 0)} itens.`, 'ok');
    }

    saveState(backupList);
  };

  // Check helper: item marked OK but missing visual real NF registration
  const isItemSemNF = (item: ProjectItem) => {
    if (item.status !== 'OK') return false;
    if (!item.nfs || item.nfs.length === 0) return true;
    // Check if NF array consists solely of s/nf identifiers
    const genericRe = /^(recebido|semnf|s.nf|receb|-|snf|nao tem|não tem)/i;
    return item.nfs.every((n) => !n.numero || genericRe.test(n.numero.trim()));
  };

  const getClientColor = (client: 'NG' | 'DEDINI' | 'HYDROCON') => {
    switch (client) {
      case 'NG':
        return '#f59e0b';
      case 'DEDINI':
        return '#3b82f6';
      case 'HYDROCON':
        return '#10b981';
      default:
        return '#f59e0b';
    }
  };

  // -------------------------------------------------------------
  // DIALOG OPERATIONS (Confirm, Launch, Delete)
  // -------------------------------------------------------------
  const openSingleNfModal = (projectId: string, subId: string, itemId: string) => {
    const proj = projetos.find((p) => p.id === projectId);
    const sub = proj?.subprojetos.find((s) => s.id === subId);
    const item = sub?.items.find((i) => i.id === itemId);
    if (!item) return;

    setNfNumero('');
    const balance = Math.max(item.qtd - item.qtdRecebida, 0);
    setNfQtd(balance > 0 ? balance : item.qtd);
    setNfData(new Date().toISOString().split('T')[0]);
    setNfObs('');

    setModalNf({
      isOpen: true,
      projectId,
      subId,
      itemId,
    });
  };

  const confirmSingleNf = () => {
    if (!modalNf) return;
    const { projectId, subId, itemId } = modalNf;
    const numClean = nfNumero.trim();
    if (!numClean) {
      alert('Favor informar o Número da Nota Fiscal (ou clique em S/NF).');
      return;
    }

    const updated = projetos.map((p) => {
      if (p.id !== projectId) return p;
      return {
        ...p,
        subprojetos: p.subprojetos.map((s) => {
          if (s.id !== subId) return s;
          return {
            ...s,
            items: s.items.map((item) => {
              if (item.id !== itemId) return item;

              const valToAdd = Number(nfQtd) || 0;
              const newNf: NF = {
                id: uid(),
                numero: numClean,
                qtd: valToAdd,
                data: nfData,
                obs: nfObs.trim() || undefined,
              };

              // Prevent identical double push duplicates
              const currentList = item.nfs ? [...item.nfs] : [];
              const exists = currentList.some((n) => n.numero === numClean && n.qtd === valToAdd);
              if (!exists) {
                currentList.push(newNf);
              }

              const newRecTotal = currentList.reduce((acc, currentVal) => acc + (Number(currentVal.qtd) || 0), 0);

              let updatedStatus: 'OK' | 'PARCIAL' | 'PEND' = 'PEND';
              if (newRecTotal >= item.qtd) {
                updatedStatus = 'OK';
              } else if (newRecTotal > 0) {
                updatedStatus = 'PARCIAL';
              }

              return {
                ...item,
                nfs: currentList,
                qtdRecebida: newRecTotal,
                status: updatedStatus,
              };
            }),
          };
        }),
      };
    });

    saveState(updated);
    setModalNf(null);
  };

  const removeSingleNf = (projId: string, subId: string, itemId: string, nfId: string) => {
    const updated = projetos.map((p) => {
      if (p.id !== projId) return p;
      return {
        ...p,
        subprojetos: p.subprojetos.map((s) => {
          if (s.id !== subId) return s;
          return {
            ...s,
            items: s.items.map((item) => {
              if (item.id !== itemId) return item;

              const cleanList = (item.nfs || []).filter((n) => n.id !== nfId);
              const newRecTotal = cleanList.reduce((acc, currentVal) => acc + (Number(currentVal.qtd) || 0), 0);

              let updatedStatus: 'OK' | 'PARCIAL' | 'PEND' = 'PEND';
              if (newRecTotal >= item.qtd) {
                updatedStatus = 'OK';
              } else if (newRecTotal > 0) {
                updatedStatus = 'PARCIAL';
              }

              return {
                ...item,
                nfs: cleanList,
                qtdRecebida: newRecTotal,
                status: updatedStatus,
              };
            }),
          };
        }),
      };
    });

    saveState(updated);
    if (modalNfDetalhe) {
      setModalNfDetalhe(null);
    }
  };

  const showNfDetails = (nf: NF, projId: string, subId: string, itemId: string, itemDesc: string) => {
    setModalNfDetalhe({
      isOpen: true,
      nf,
      projId,
      subId,
      itemId,
      itemDesc,
    });
  };

  // -------------------------------------------------------------
  // BATCH CONTROL (Lançamento em Lote)
  // -------------------------------------------------------------
  const openBatchModal = (projectId: string) => {
    const proj = projetos.find((p) => p.id === projectId);
    if (!proj) return;

    setLoteNfNumero('');
    setLoteNfData(new Date().toISOString().split('T')[0]);
    setLoteBusca('');

    // Prepopulate batch selection for items with positive balance remaining
    const currentSel: typeof loteSelection = {};
    proj.subprojetos.forEach((sub) => {
      sub.items.forEach((item) => {
        const remaining = Math.max(item.qtd - item.qtdRecebida, 0);
        if (remaining > 0) {
          currentSel[item.id] = {
            selected: false,
            qtd: remaining,
            max: remaining,
          };
        }
      });
    });

    setLoteSelection(currentSel);
    setModalLote({
      isOpen: true,
      projectId,
    });
  };

  const confirmBatchNf = () => {
    if (!modalLote) return;
    const { projectId } = modalLote;
    const nfNumClean = loteNfNumero.trim();
    if (!nfNumClean) {
      alert('Favor informar o Número da Nota para o lançamento em lote.');
      return;
    }

    const selectedKeys = Object.keys(loteSelection).filter((k) => loteSelection[k].selected);
    if (selectedKeys.length === 0) {
      alert('Nenhum item pendente foi selecionado abaixo. Marque as caixas de seleção.');
      return;
    }

    const updated = projetos.map((p) => {
      if (p.id !== projectId) return p;
      return {
        ...p,
        subprojetos: p.subprojetos.map((sub) => {
          return {
            ...sub,
            items: sub.items.map((item) => {
              const selMeta = loteSelection[item.id];
              if (!selMeta || !selMeta.selected) return item;

              const valToAdd = Number(selMeta.qtd) || 0;
              const newNf: NF = {
                id: uid(),
                numero: nfNumClean,
                qtd: valToAdd,
                data: loteNfData,
                obs: 'Entrada efetuada em Lote',
              };

              // Safely append while checking duplication
              const currentList = item.nfs ? [...item.nfs] : [];
              const exists = currentList.some((n) => n.numero === nfNumClean && n.qtd === valToAdd);
              if (!exists) {
                currentList.push(newNf);
              }

              const newRecTotal = currentList.reduce((acc, currentVal) => acc + (Number(currentVal.qtd) || 0), 0);

              let updatedStatus: 'OK' | 'PARCIAL' | 'PEND' = 'PEND';
              if (newRecTotal >= item.qtd) {
                updatedStatus = 'OK';
              } else if (newRecTotal > 0) {
                updatedStatus = 'PARCIAL';
              }

              return {
                ...item,
                nfs: currentList,
                qtdRecebida: newRecTotal,
                status: updatedStatus,
              };
            }),
          };
        }),
      };
    });

    saveState(updated);
    setModalLote(null);
    addLog(`NF ${nfNumClean} lançada em lote para ${selectedKeys.length} itens com sucesso!`, 'ok');
  };

  const toggleAllBatchItems = (checked: boolean) => {
    const updated = { ...loteSelection };
    const lowercaseFilter = loteBusca.toLowerCase();

    // Scan inside active project items
    const activeProj = projetos.find((p) => p.id === modalLote?.projectId);
    if (!activeProj) return;

    activeProj.subprojetos.forEach((sub) => {
      sub.items.forEach((item) => {
        if (updated[item.id]) {
          const matchText =
            item.descricao.toLowerCase().includes(lowercaseFilter) ||
            (item.req || '').toLowerCase().includes(lowercaseFilter) ||
            (item.po || '').toLowerCase().includes(lowercaseFilter);

          if (matchText) {
            updated[item.id].selected = checked;
          }
        }
      });
    });

    setLoteSelection(updated);
  };

  // -------------------------------------------------------------
  // DELETE & EMPTY PROJECT ACTIONS
  // -------------------------------------------------------------
  const deleteProjectClick = (projId: string) => {
    setModalDel(projId);
  };

  const confirmDeleteProject = () => {
    if (!modalDel) return;
    const target = modalDel;
    const isCurrentDeleted = currentProjectId === target;

    const filtered = projetos.filter((p) => p.id !== target);
    saveState(filtered);
    setModalDel(null);

    if (isCurrentDeleted) {
      setCurrentProjectId(filtered.length > 0 ? filtered[0].id : null);
    }
  };

  const clearCurrentClientData = () => {
    const hasData = projetos.some((p) => p.cliente === currentClient);
    if (!hasData) {
      alert(`Nenhum item cadastrado para o cliente ${currentClient}.`);
      return;
    }

    if (
      confirm(
        `Deseja realmente remover TODOS os projetos associados à ${currentClient}?\nEsta ação vai zerar os históricos e é irreversível.`
      )
    ) {
      const rest = projetos.filter((p) => p.cliente !== currentClient);
      saveState(rest);
      setCurrentProjectId(null);
      addLog(`Dados limpos para a aba de projetos ${currentClient}`, 'warn');
    }
  };

  // -------------------------------------------------------------
  // DATA EXPORT PIPELINES (Outstanding, Excel, PDF)
  // -------------------------------------------------------------
  const exportXlsxProject = (projId: string) => {
    const proj = projetos.find((p) => p.id === projId);
    if (!proj) return;

    const wb = XLSX.utils.book_new();

    proj.subprojetos.forEach((sub) => {
      const content = [
        ['POS', 'DESCRIÇÃO', 'DESENHO', 'CÓDIGO', 'MATERIAL', 'DIMENSÃO', 'PEDIDO', 'RECEBIDO', 'SALDO', 'STATUS', 'NOTAS FISCAIS'],
      ];

      sub.items.forEach((i) => {
        const saldo = Math.max(i.qtd - i.qtdRecebida, 0);
        const nfNums = (i.nfs || []).map((nf) => nf.numero).join(', ');
        content.push([
          i.pos || i.des || '',
          i.descricao,
          i.desenho || i.nr || '',
          i.po || i.req || '',
          i.material || '',
          i.dimensao || '',
          String(i.qtd),
          String(i.qtdRecebida),
          String(saldo),
          i.status,
          nfNums,
        ]);
      });

      const ws = XLSX.utils.aoa_to_sheet(content);
      // Clean sheet title from invalid excel characters
      const sheetTitle = sub.nome.substring(0, 30).replace(/[\/\\*?:[\]]/g, '_');
      XLSX.utils.book_append_sheet(wb, ws, sheetTitle);
    });

    XLSX.writeFile(wb, `${proj.cliente}_${proj.nome.replace(/\s+/g, '_')}_RELATORIO.xlsx`);
  };

  const exportFaltantesConsolidado = () => {
    const activeProjs = projetos.filter((p) => p.cliente === currentClient);
    if (activeProjs.length === 0) {
      alert('Nenhum projeto registrado neste cliente para exportação.');
      return;
    }

    const wb = XLSX.utils.book_new();
    const today = new Date().toLocaleDateString('pt-BR');

    // Tab 1: Global Summary of Missing Items
    const summaryRows = [
      [`2T SOLUÇÕES — ${currentClient} — PEÇAS E MATERIAIS FALTANTES`],
      [`Gerado em: ${today}   |   Total de Projetos: ${activeProjs.length}`],
      [],
      [
        'PROJETO',
        'SUBPROJETO',
        'POS',
        'DESCRIÇÃO',
        'DESENHO',
        'CÓDIGO',
        'MATERIAL',
        'DIMENSÃO',
        'QTD PED',
        'QTD REC',
        'SALDO FALTANTE',
        'STATUS',
      ],
    ];

    let overallTotalMissing = 0;
    const projectSummaryList: { name: string; missing: number }[] = [];

    activeProjs.forEach((proj) => {
      let missingInProject = 0;
      proj.subprojetos.forEach((sub) => {
        const listFaltantes = sub.items.filter((i) => i.status !== 'OK');
        listFaltantes.forEach((item) => {
          const balance = Math.max(item.qtd - item.qtdRecebida, 0);
          missingInProject += balance;
          overallTotalMissing += balance;

          summaryRows.push([
            proj.nome,
            sub.nome,
            item.pos || item.des || '',
            item.descricao,
            item.desenho || item.nr || '',
            item.po || item.req || '',
            item.material || '',
            item.dimensao || '',
            String(item.qtd),
            String(item.qtdRecebida),
            String(balance),
            item.status,
          ]);
        });
      });

      if (missingInProject > 0) {
        projectSummaryList.push({ name: proj.nome, missing: missingInProject });
      }
    });

    summaryRows.push([]);
    summaryRows.push([
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      'TOTAL CONSOLIDADO:',
      String(overallTotalMissing),
      '',
    ]);

    const summaryWs = XLSX.utils.aoa_to_sheet(summaryRows);
    summaryWs['!cols'] = [
      { wch: 25 },
      { wch: 25 },
      { wch: 8 },
      { wch: 35 },
      { wch: 15 },
      { wch: 15 },
      { wch: 15 },
      { wch: 20 },
      { wch: 8 },
      { wch: 8 },
      { wch: 12 },
      { wch: 10 },
    ];
    XLSX.utils.book_append_sheet(wb, summaryWs, 'CONSOLIDADO FALTANTES');

    // Tab 2: Dashboard Distribution Table
    const distRows = [
      [`2T SOLUÇÕES — RESUMO DE SALDO FALTANTE POR PROJETO`],
      [`Gerado em: ${today}`],
      [],
      ['PROJETO', 'SALDO FALTANTE'],
    ];

    projectSummaryList.forEach((it) => {
      distRows.push([it.name, String(it.missing)]);
    });
    distRows.push([]);
    distRows.push(['TOTAL GERAL', String(overallTotalMissing)]);

    const distWs = XLSX.utils.aoa_to_sheet(distRows);
    distWs['!cols'] = [{ wch: 45 }, { wch: 18 }];
    XLSX.utils.book_append_sheet(wb, distWs, 'TABELA COMPORTAMENTAL');

    // Individual Tabs per project showing its own missing list
    activeProjs.forEach((proj) => {
      const projFaltantes: any[][] = [];
      proj.subprojetos.forEach((sub) => {
        sub.items
          .filter((i) => i.status !== 'OK')
          .forEach((i) => {
            projFaltantes.push([
              sub.nome,
              i.pos || i.des || '',
              i.descricao,
              i.desenho || i.nr || '',
              i.po || i.req || '',
              i.material || '',
              i.dimensao || '',
              String(i.qtd),
              String(i.qtdRecebida),
              String(i.qtd - i.qtdRecebida),
              i.status,
            ]);
          });
      });

      if (projFaltantes.length === 0) return;

      const individualRows = [
        [proj.nome],
        [`Cliente: ${proj.cliente}   |   Relatório de Faltas — ${today}`],
        [],
        ['SUBPROJETO', 'POS', 'DESCRIÇÃO', 'DESENHO', 'CÓDIGO', 'MATERIAL', 'DIMENSÃO', 'PEDIDO', 'RECEBIDO', 'SALDO', 'STATUS'],
        ...projFaltantes,
      ];

      const wsProj = XLSX.utils.aoa_to_sheet(individualRows);
      wsProj['!cols'] = [
        { wch: 25 },
        { wch: 8 },
        { wch: 35 },
        { wch: 12 },
        { wch: 15 },
        { wch: 15 },
        { wch: 18 },
        { wch: 8 },
        { wch: 8 },
        { wch: 10 },
        { wch: 10 },
      ];
      const nameTab = proj.nome.substring(0, 28).replace(/[\/\\*?:[\]]/g, '_');
      XLSX.utils.book_append_sheet(wb, wsProj, nameTab);
    });

    XLSX.writeFile(wb, `${currentClient}_RELATORIO_CONSOLIDADO_FALTANTES.xlsx`);
  };

  const exportFaltantesXlsxSingle = (projectId: string) => {
    const proj = projetos.find((p) => p.id === projectId);
    if (!proj) return;

    const wb = XLSX.utils.book_new();
    const today = new Date().toLocaleDateString('pt-BR');

    const rowsResumo = [
      [`PEÇAS FALTANTES — ${proj.nome}`],
      [`Cliente: ${proj.cliente}   |   Gerado em: ${today}`],
      [],
      ['SUBPROJETO', 'POS', 'DESCRIÇÃO', 'DESENHO', 'CÓDIGO', 'MATERIAL', 'DIMENSÃO', 'QTD PEDIDA', 'QTD RECEBIDA', 'SALDO', 'STATUS'],
    ];

    let totalSaldo = 0;
    proj.subprojetos.forEach((sub) => {
      const listFaltantes = sub.items.filter((i) => i.status !== 'OK');
      listFaltantes.forEach((item) => {
        const saldo = Math.max(item.qtd - item.qtdRecebida, 0);
        totalSaldo += saldo;
        rowsResumo.push([
          sub.nome,
          item.pos || item.des || '',
          item.descricao,
          item.desenho || item.nr || '',
          item.po || item.req || '',
          item.material || '',
          item.dimensao || '',
          String(item.qtd),
          String(item.qtdRecebida),
          String(saldo),
          item.status,
        ]);
      });
    });

    rowsResumo.push([]);
    rowsResumo.push(['', '', '', '', '', '', '', '', 'TOTAL FALTANTES:', String(totalSaldo), '']);

    const wsFaltantes = XLSX.utils.aoa_to_sheet(rowsResumo);
    wsFaltantes['!cols'] = [
      { wch: 25 },
      { wch: 8 },
      { wch: 35 },
      { wch: 12 },
      { wch: 15 },
      { wch: 15 },
      { wch: 18 },
      { wch: 10 },
      { wch: 12 },
      { wch: 10 },
      { wch: 10 },
    ];

    XLSX.utils.book_append_sheet(wb, wsFaltantes, 'SALDOS PENDENTES');
    XLSX.writeFile(wb, `${proj.cliente}_${proj.nome.replace(/\s+/g, '_')}_FALTANTES_CONSOL.xlsx`);
  };

  // Convert custom RGB values for jspdf-autotable matching
  const executeSelectedPdfPrint = () => {
    if (pdfSelectedProjects.length === 0) {
      alert('Favor selecionar ao menos um projeto da lista.');
      return;
    }

    const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
    const today = new Date().toLocaleString('pt-BR');
    
    // Choose theme colors visually pleasing based on client brand
    const rgbMap: { [key: string]: [number, number, number] } = {
      NG: [180, 100, 0],
      DEDINI: [30, 80, 180],
      HYDROCON: [20, 130, 60],
    };
    const color = rgbMap[currentClient] || [180, 100, 0];

    const listProjs = projetos.filter((p) => pdfSelectedProjects.includes(p.id));
    let isFirst = true;

    listProjs.forEach((proj) => {
      if (!isFirst) {
        doc.addPage();
      }
      isFirst = false;

      // Draw custom visual background and banner header
      doc.setFillColor(255, 255, 255);
      doc.rect(0, 0, 297, 210, 'F');
      doc.setFillColor(...color);
      doc.rect(0, 0, 297, 18, 'F');

      doc.setTextColor(255, 255, 255);
      doc.setFontSize(11);
      doc.setFont('helvetica', 'bold');
      doc.text(`2T SOLUÇÕES — CLIENTE: ${proj.cliente} — PROJETO: ${proj.nome.toUpperCase()}`, 8, 11);

      doc.setFontSize(7.5);
      doc.setFont('helvetica', 'normal');
      doc.text(`Relatório Gerencial de Controle de Recebimento de Materiais e Peças Fabricadas  |  Data: ${today}`, 8, 15);

      let currentY = 22;

      proj.subprojetos.forEach((sub) => {
        let itemsFiltered = sub.items;
        if (pdfFiltroStatus === 'PEND') itemsFiltered = sub.items.filter((i) => i.status !== 'OK');
        if (pdfFiltroStatus === 'OK') itemsFiltered = sub.items.filter((i) => i.status === 'OK');

        if (itemsFiltered.length === 0) return;

        if (currentY > 185) {
          doc.addPage();
          doc.setFillColor(255, 255, 255);
          doc.rect(0, 0, 297, 210, 'F');
          doc.setFillColor(...color);
          doc.rect(0, 0, 297, 12, 'F');
          doc.setTextColor(255, 255, 255);
          doc.setFontSize(8);
          doc.setFont('helvetica', 'bold');
          doc.text(`${proj.nome} (Continuação...)`, 8, 8);
          currentY = 16;
        }

        // Draw Subproject label bar
        doc.setTextColor(...color);
        doc.setFontSize(8.5);
        doc.setFont('helvetica', 'bold');
        doc.text(`▸ ${sub.nome.substring(0, 95)}`, 8, currentY + 3);
        currentY += 5;

        const bodyData = itemsFiltered.map((i) => {
          const numNfUnicos = Array.from(
            new Set((i.nfs || []).map((n) => n.numero).filter((n) => n && !/^recebido$/i.test(n)))
          );
          return [
            i.pos || i.des || '',
            i.descricao || '',
            i.desenho || i.nr || '',
            i.po || i.req || '',
            i.material || '',
            i.dimensao || '',
            i.qtd,
            i.qtdRecebida,
            i.qtd - i.qtdRecebida,
            i.status,
            numNfUnicos.join(', '),
          ];
        });

        (doc as any).autoTable({
          startY: currentY,
          head: [['POS', 'DESCRIÇÃO', 'DESENHO', 'CÓDIGO', 'MATERIAL', 'DIMENSÃO', 'PED', 'REC', 'SALDO', 'STATUS', 'NFs']],
          body: bodyData,
          styles: {
            fontSize: 6.5,
            cellPadding: 1.8,
            textColor: [30, 30, 30],
            fillColor: [255, 255, 255],
            lineColor: [210, 210, 210],
            lineWidth: 0.1,
          },
          headStyles: {
            fillColor: color,
            textColor: [255, 255, 255],
            fontStyle: 'bold',
            fontSize: 7,
          },
          alternateRowStyles: { fillColor: [248, 248, 248] },
          didParseCell: (data: any) => {
            if (data.section === 'body' && data.column.index === 9) {
              const statusVal = data.cell.raw;
              if (statusVal === 'OK') {
                data.cell.styles.textColor = [20, 120, 50]; // green font
              } else if (statusVal === 'PARCIAL') {
                data.cell.styles.textColor = [180, 80, 0]; // orange font
              } else {
                data.cell.styles.textColor = [180, 30, 30]; // red font
              }
            }
            if (data.section === 'body' && data.column.index === 8) {
              const numSaldo = Number(data.cell.raw);
              if (numSaldo > 0) {
                data.cell.styles.textColor = [180, 30, 30];
              } else {
                data.cell.styles.textColor = [20, 120, 50];
              }
            }
          },
          columnStyles: {
            0: { cellWidth: 9 },
            1: { cellWidth: 50 },
            2: { cellWidth: 15 },
            3: { cellWidth: 16 },
            4: { cellWidth: 20 },
            5: { cellWidth: 26 },
            6: { cellWidth: 9, halign: 'right' },
            7: { cellWidth: 9, halign: 'right' },
            8: { cellWidth: 10, halign: 'right' },
            9: { cellWidth: 14 },
            10: { cellWidth: 28 },
          },
          margin: { left: 8, right: 8 },
          theme: 'grid',
        });

        currentY = (doc as any).lastAutoTable.finalY + 4;
      });

      // Bottom footer information
      doc.setTextColor(140, 140, 140);
      doc.setFontSize(6);
      doc.setFont('helvetica', 'normal');
      doc.text('2T SOLUÇÕES — Gestão e Monitoramento Consolidado de Recebimento de Peças', 8, 204);
      doc.text(`Página ${(doc as any).internal.getCurrentPageInfo().pageNumber}`, 282, 204);
    });

    const fileLabel = listProjs.length === 1
      ? `${listProjs[0].cliente}_${listProjs[0].nome.replace(/\s+/g, '_')}`
      : `${currentClient}_PROJETOS_EXPORT_PDF_${today.split(' ')[0]}`;

    doc.save(`${fileLabel}.pdf`);
    setModalExportPdf(false);
  };

  // -------------------------------------------------------------
  // BACKUPS READ & WRITE SYSTEM (JSON Import/Export)
  // -------------------------------------------------------------
  const exportBackupJson = (isAuto: boolean = false) => {
    try {
      const dataStr = JSON.stringify({ projetos }, null, 2);
      const blob = new Blob([dataStr], { type: 'application/json' });
      const now = new Date();
      const hh = String(now.getHours()).padStart(2, '0');
      const mm = String(now.getMinutes()).padStart(2, '0');

      if (!isAuto) {
        const urlValue = URL.createObjectURL(blob);
        const aElement = document.createElement('a');
        const timestamp = now.toISOString().replace(/[:.]/g, '-').slice(0, 16);
        aElement.href = urlValue;
        aElement.download = `2T_PROJETOS_BACKUP_${timestamp}.json`;
        aElement.click();
        URL.revokeObjectURL(urlValue);
      }

      setLastBackup(`${hh}:${mm}`);
      setIsAutoBackup(isAuto);
    } catch (e) {
      console.error("Backup failed", e);
    }
  };

  const handleBackupUploadChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const text = event.target?.result as string;
        const data = JSON.parse(text);
        
        let targetList: any[] = [];
        if (Array.isArray(data)) {
          targetList = data;
        } else if (data && typeof data === 'object') {
          if (Array.isArray(data.projetos)) {
            targetList = data.projetos;
          } else if (Array.isArray(data.projects)) {
            targetList = data.projects;
          }
        }

        if (targetList.length === 0) {
          throw new Error('Arquivo de backup vazio ou formato de carregamento não suportado.');
        }

        const migrated = migrateOldDataToNewSchema(targetList);
        const totalProjs = migrated.length;
        const totalRows = migrated.reduce(
          (sum: number, p: Project) => sum + (p.subprojetos || []).reduce((b, s) => b + (s.items || []).length, 0),
          0
        );

        if (
          confirm(
            `Deseja realmente restaurar este backup?\n\n- Total de Projetos no Backup: ${totalProjs}\n- Total de Itens: ${totalRows}\n\nATENÇÃO: Toda a base local de dados atual será substituída por este arquivo.`
          )
        ) {
          saveState(migrated);
          setCurrentProjectId(migrated.length > 0 ? migrated[0].id : null);
          clearLogs();
          addLog(`Backup carregado com sucesso! ${totalProjs} projetos restaurados na base de dados.`, 'ok');
        }
      } catch (err: any) {
        alert(`Falha ao ler o backup. Erro: ${err?.message || err}`);
      }
    };
    reader.readAsText(file);
    e.target.value = '';
  };

  // -------------------------------------------------------------
  // CALCULATED AD-HOC DATA STATISTICS
  // -------------------------------------------------------------
  const activeClientProjs = projetos.filter((p) => p.cliente === currentClient);
  const activeProj = projetos.find((p) => p.id === currentProjectId);

  // Global counts for active client
  const globalItemsCount = activeClientProjs.reduce(
    (acc, p) => acc + (p.subprojetos || []).reduce((sSum, sub) => sSum + (sub.items || []).length, 0),
    0
  );
  const globalRecebidosCount = activeClientProjs.reduce(
    (acc, p) => acc + (p.subprojetos || []).reduce((sSum, sub) => sSum + (sub.items || []).filter((i) => i.status === 'OK').length, 0),
    0
  );
  const globalPendentesCount = globalItemsCount - globalRecebidosCount;

  // 1-to-1 visual rendering helpers
  const countFoldedGroupItems = (sub: SubProject) => {
    return sub.items.length;
  };

  return (
    <div className="flex flex-col min-h-screen bg-[#070707] text-[#ebebeb] font-sans overflow-x-hidden select-none">
      
      {/* ────────────────────────────────────────────────────────
          HEADER BANNER
          ──────────────────────────────────────────────────────── */}
      <header className="flex flex-col md:flex-row items-center justify-between gap-4 px-6 py-4 bg-[#0d0d0d] border-b border-[#211603] sticky top-0 z-50 shadow-md">
        <div className="flex flex-col items-center md:items-start">
          <div className="flex items-center gap-2">
            <span className="text-sm font-semibold tracking-[4px] text-amber-500 font-mono">2T SOLUÇÕES</span>
            <span className="text-xs text-[#555] font-mono">/</span>
            <span className="text-xs font-medium tracking-[2px] text-[#888] font-mono">SISTEMA DE PROJETOS UNIFICADO</span>
          </div>
          <p className="text-[10px] text-[#555] uppercase tracking-wider mt-0.5 font-mono">Controle e Validação de Recebimento Físico</p>
        </div>

        <div className="flex flex-wrap items-center justify-center gap-6">
          <div 
            onClick={() => exportBackupJson(false)}
            className="flex flex-col items-end cursor-pointer group hover:opacity-90 transition-opacity"
            title="Clique para forçar cópia de segurança manual (.json)"
          >
            <span className={`text-[15px] font-mono font-bold ${isAutoBackup ? 'text-green-500' : 'text-amber-500'}`}>
              {lastBackup}
            </span>
            <span className="text-[9px] text-[#555] group-hover:text-amber-500 font-mono tracking-wider">
              {isAutoBackup ? 'AUTOBACKUP' : 'BACKUP MANUAL'}
            </span>
          </div>

          <div className="h-6 w-[1px] bg-[#222]" />

          <div className="flex flex-col items-end">
            <span className="text-lg font-mono font-bold text-amber-500">{globalItemsCount}</span>
            <span className="text-[9px] text-[#555] tracking-wider font-mono">PEÇAS TOTAIS</span>
          </div>

          <div className="flex flex-col items-end">
            <span className="text-lg font-mono font-bold text-green-500">{globalRecebidosCount}</span>
            <span className="text-[9px] text-[#555] tracking-wider font-mono">RECEBIDAS</span>
          </div>

          <div className="flex flex-col items-end">
            <span className="text-lg font-mono font-bold text-orange-400">{globalPendentesCount}</span>
            <span className="text-[9px] text-[#555] tracking-wider font-mono">PENDENTES</span>
          </div>
        </div>
      </header>

      {/* ────────────────────────────────────────────────────────
          TAB NAVIGATION FOR REGISTERED CLIENTS
          ──────────────────────────────────────────────────────── */}
      <nav id="client-tabs" className="flex border-b border-[#1c1c1c] bg-[#0d0d0d] px-6">
        {(['NG', 'DEDINI', 'HYDROCON'] as const).map((cli) => {
          const isActive = currentClient === cli;
          const projCount = projetos.filter((p) => p.cliente === cli).length;
          
          return (
            <button
              id={`tab-btn-${cli}`}
              key={cli}
              onClick={() => handleClientSwitch(cli)}
              className={`flex items-center gap-2 py-3 px-6 text-xs font-semibold uppercase tracking-wider cursor-pointer border-b-2 transition-all ${
                isActive
                  ? 'border-amber-500 text-amber-500 bg-[#121212]'
                  : 'border-transparent text-gray-500 hover:text-gray-300 hover:bg-[#0f0f0f]'
              }`}
            >
              <span>{cli}</span>
              <span className="px-1.5 py-0.5 rounded-full text-[10px] font-mono bg-[#1a1a1a] text-gray-400 font-bold">
                {projCount}
              </span>
            </button>
          );
        })}
      </nav>

      {/* ────────────────────────────────────────────────────────
          MAIN WORKSPACE LAYOUT
          ──────────────────────────────────────────────────────── */}
      <main id="main" className="flex flex-1 flex-col lg:flex-row">
        
        {/* SIDEBAR: Spreadsheet Records List */}
        <section id="sidebar" className="w-full lg:w-72 bg-[#0a0a0a] border-r border-[#1a1a1a] flex flex-col shrink-0">
          
          <div className="flex items-center justify-between p-3 border-b border-[#1a1a1a]">
            <span className="text-[11px] font-bold text-gray-400 tracking-widest font-mono uppercase">
              Projetos {currentClient}
            </span>
            <div className="flex items-center gap-1">
              <button
                onClick={() => exportBackupJson(false)}
                className="p-1 px-1.5 rounded bg-[#111] hover:bg-[#1f1f1f] text-amber-500 text-xs border border-[#222]"
                title="Download Backup"
              >
                💾
              </button>
              <button
                onClick={() => backupInputRef.current?.click()}
                className="p-1 px-1.5 rounded bg-[#111] hover:bg-[#1f1f1f] text-green-500 text-xs border border-[#222]"
                title="Restaurar Backup"
              >
                📂
              </button>
              <button
                onClick={() => {
                  setModalExportPdf(true);
                  setPdfSelectedProjects([]);
                }}
                className="p-1 px-1.5 rounded bg-[#111] hover:bg-[#1f1f1f] text-purple-400 text-xs border border-[#222]"
                title="Imprimir PDF Multi-Projeto"
              >
                🖨
              </button>
              <button
                onClick={exportFaltantesConsolidado}
                className="p-1 px-1.5 rounded bg-[#111] hover:bg-[#1f1f1f] text-orange-400 text-xs border border-[#222]"
                title="Exportar Planilha de Faltantes Geral"
              >
                📊
              </button>
              <button
                onClick={clearCurrentClientData}
                className="p-1 px-1.5 rounded bg-[#111] hover:bg-[#1f1f1f] text-red-500 text-xs border border-[#222]"
                title="Limpar todos os projetos"
              >
                🗑
              </button>
            </div>
          </div>

          <div className="flex-1 overflow-y-auto p-2 space-y-1.5 max-h-[350px] lg:max-h-none">
            {activeClientProjs.length === 0 ? (
              <div className="p-4 text-center text-xs text-gray-500 italic">
                Nenhum projeto importado. Use o botão + IMP. abaixo ou arraste sua planilha.
              </div>
            ) : (
              activeClientProjs.map((p) => {
                const totalItemCount = p.subprojetos.reduce((acc, s) => acc + s.items.length, 0);
                const okCount = p.subprojetos.reduce((acc, s) => acc + s.items.filter((i) => i.status === 'OK').length, 0);
                const sNfCount = p.subprojetos.reduce((acc, s) => acc + s.items.filter((i) => isItemSemNF(i)).length, 0);
                const pct = totalItemCount > 0 ? Math.round((okCount / totalItemCount) * 100) : 0;

                const isSelected = p.id === currentProjectId;

                return (
                  <div
                    key={p.id}
                    onClick={() => {
                      setCurrentProjectId(p.id);
                      setFilterText('');
                      setFilterStatus('ALL');
                    }}
                    className={`p-2.5 rounded cursor-pointer transition-all flex items-center justify-between border ${
                      isSelected
                        ? 'bg-[#181308] border-amber-600/50'
                        : 'bg-[#0f0f0f] border-transparent hover:bg-[#141414]'
                    }`}
                  >
                    <div className="min-width-0 pr-2">
                      <h4 className="text-xs font-bold text-gray-200 truncate leading-tight">{p.nome}</h4>
                      <p className="text-[10px] text-gray-500 mt-1 font-mono">
                        {totalItemCount} itens · {p.subprojetos.length} subs
                        {sNfCount > 0 && (
                          <span className="text-amber-500 font-bold ml-1">({sNfCount} s/NF)</span>
                        )}
                      </p>
                    </div>

                    <span
                      className={`text-[9px] font-bold font-mono px-1.5 py-0.5 rounded shrink-0 ${
                        pct === 100 && sNfCount === 0
                          ? 'bg-green-900/40 text-green-400 border border-green-700/30'
                          : pct === 100 && sNfCount > 0
                          ? 'bg-amber-900/40 text-amber-400 border border-amber-700/30'
                          : 'bg-[#1c1c1c] text-gray-400'
                      }`}
                    >
                      {pct === 100 && sNfCount === 0 ? '✓ OK' : sNfCount > 0 && pct === 100 ? '⚠ S/NF' : `${pct}%`}
                    </span>
                  </div>
                );
              })
            )}
          </div>

          <div className="p-3 border-t border-[#1a1a1a] bg-[#0c0c0c] flex flex-col gap-2">
            <button
              onClick={triggerImportClick}
              className="w-full py-2 rounded bg-amber-500 hover:bg-amber-600 text-black text-xs font-mono font-bold tracking-widest cursor-pointer transition-colors shadow"
            >
              + IMPORTAR ARQUIVO
            </button>
            <input
              type="file"
              ref={fileInputRef}
              onChange={handleImportFileChange}
              accept=".xlsx,.xls,.pdf"
              className="hidden"
            />
            <input
              type="file"
              ref={backupInputRef}
              onChange={handleBackupUploadChange}
              accept=".json"
              className="hidden"
            />
          </div>
        </section>

        {/* WORKSPACE CONTENT PANELS */}
        <section id="content" className="flex-1 flex flex-col p-4 bg-[#070707] min-w-0">
          
          {/* PARSER SELECTOR PILLS */}
          <div className="w-full flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 p-3 bg-[#0c0c0c] border border-[#1a1a1a] rounded mb-3">
            <div className="flex items-center gap-2">
              <span className="text-[10px] text-gray-500 font-bold uppercase tracking-wider font-mono">Layout do Parser:</span>
              <div className="flex flex-wrap gap-1">
                {(['NG', 'DEDINI', 'HYDROCON'] as const).map((parserType) => (
                  <button
                    key={parserType}
                    onClick={() => handleParserSwitch(parserType)}
                    className={`px-2.5 py-1 text-[10px] font-bold font-mono tracking-wide rounded-full border transition-all cursor-pointer ${
                      currentParser === parserType
                        ? 'bg-amber-500/10 border-amber-500 text-amber-500'
                        : 'bg-[#141414] border-[#252525] text-gray-500 hover:text-gray-300'
                    }`}
                  >
                    {parserType} — {parserType === 'NG' ? 'Excel T35' : parserType === 'DEDINI' ? 'PDF Korp' : 'PDF Romaneio'}
                  </button>
                ))}
              </div>
            </div>

            <div className="text-[10px] text-gray-500 font-mono tracking-wider">
              {currentParser === 'NG' && '📂 Importa faturamento .XLSX do sistema T35 (Abas de projeto)'}
              {currentParser === 'DEDINI' && '📄 Processa os relatórios de engenharia da árvore estrutural (DEDINI)'}
              {currentParser === 'HYDROCON' && '📄 Mapeia os dados do romaneio de expedição e volumes expedidos'}
            </div>
          </div>

          {/* DRAG AND DROP ZONE */}
          <div
            id="import-zone"
            onDragOver={handleDragOver}
            onDrop={handleDrop}
            onClick={triggerImportClick}
            className="group w-full py-6 px-4 bg-[#0a0a0a] hover:bg-[#121212] border border-dashed border-[#222] hover:border-amber-500/40 rounded flex flex-col sm:flex-row items-center justify-center gap-4 cursor-pointer transition-all mb-4 text-center sm:text-left"
          >
            <div className="p-3 bg-[#111] group-hover:bg-[#1a150c] rounded text-xl text-amber-500 transition-colors">
              📥
            </div>
            <div>
              <h3 className="text-xs font-bold font-mono tracking-wider text-gray-200">
                Arraste um PDF / Planilha aqui ou clique para selecionar
              </h3>
              <p className="text-[10px] text-gray-500 mt-1 font-mono">
                Processador inteligente associado com o layout selecionado ({currentParser})
              </p>
            </div>
          </div>

          {/* ACTIVE IMPORTING LOG VIEW */}
          {showLogWindow && (
            <div className="w-full p-3 bg-[#0d0d0d] border border-amber-600/20 rounded-md mb-4 text-xs font-mono max-h-40 overflow-y-auto space-y-1">
              <div className="flex items-center justify-between border-b border-[#222] pb-1.5 mb-2">
                <span className="text-amber-500 text-[10px] font-bold">HISTÓRICO DA ATUAL IMPORTAÇÃO</span>
                <button
                  onClick={clearLogs}
                  className="text-[9px] text-gray-500 hover:text-gray-300 underline uppercase"
                >
                  Limpar log
                </button>
              </div>
              {importLogs.map((log, idx) => (
                <div
                  key={idx}
                  className={`${
                    log.type === 'err'
                      ? 'text-red-400'
                      : log.type === 'warn'
                      ? 'text-orange-400'
                      : log.type === 'ok'
                      ? 'text-green-400'
                      : 'text-gray-400'
                  }`}
                >
                  {log.msg}
                </div>
              ))}
            </div>
          )}

          {/* MAIN GRID VIEW FOR CHOSEN DATABASE RECORD */}
          {!activeProj ? (
            <div className="flex-1 flex flex-col items-center justify-center py-16 px-4 border border-[#141414] rounded-md bg-[#090909]">
              <FolderOpen className="h-10 w-10 text-gray-600 mb-2" />
              <h3 className="text-xs font-bold uppercase tracking-widest text-gray-400">Nenhum Projeto Selecionado</h3>
              <p className="text-[11px] text-gray-500 mt-1.5 text-center max-w-sm font-mono leading-relaxed">
                Escolha uma planilha na barra lateral de "{currentClient}" ou faça upload de seu documento fonte para iniciar.
              </p>
            </div>
          ) : (
            <div key={activeProj.id} className="flex-1 flex flex-col min-w-0">
              
              {/* HEADING DASHBOARD INFO CARD */}
              <div className="flex flex-col md:flex-row items-start md:items-center justify-between gap-4 p-4 border border-[#1c1c1c] bg-[#0a0a0a] rounded mb-3">
                <div>
                  <h2 className="text-sm font-bold tracking-wider font-mono text-amber-500 uppercase flex items-center gap-2">
                    <span className="inline-block w-2.5 h-2.5 rounded-full" style={{ backgroundColor: getClientColor(activeProj.cliente) }} />
                    {activeProj.nome}
                  </h2>
                  <p className="text-[10px] text-gray-500 mt-1 uppercase tracking-wider font-mono">
                    Cliente Fonte: {activeProj.cliente} &nbsp;·&nbsp; Subprojetos: {activeProj.subprojetos.length}
                  </p>
                </div>

                <div className="flex items-center gap-2 flex-wrap">
                  <button
                    onClick={() => exportFaltantesXlsxSingle(activeProj.id)}
                    className="p-1 px-3 bg-[#111] hover:bg-[#1a1a1a] text-orange-400 border border-[#222] text-[10px] font-mono rounded cursor-pointer transition-colors"
                  >
                    📊 GERAR OUTSTANDING (FALTANTES)
                  </button>
                  <button
                    onClick={() => exportXlsxProject(activeProj.id)}
                    className="p-1 px-3 bg-[#111] hover:bg-[#1a1a1a] text-amber-500 border border-[#222] text-[10px] font-mono rounded cursor-pointer transition-colors"
                  >
                    📊 EXPORTAR BASE XLSX
                  </button>
                  <button
                    onClick={() => deleteProjectClick(activeProj.id)}
                    className="p-1 px-2 bg-[#1a0f0f] hover:bg-red-950/40 text-red-500 border border-red-900/20 text-[10px] font-mono rounded cursor-pointer transition-colors"
                    title="Excluir Projeto"
                  >
                    🗑
                  </button>
                </div>
              </div>

              {/* STAT BALANCE PROGRESS GRAPHIC */}
              {(() => {
                const totalItems = activeProj.subprojetos.reduce((acc, s) => acc + s.items.length, 0);
                const okItems = activeProj.subprojetos.reduce((acc, s) => acc + s.items.filter((i) => i.status === 'OK').length, 0);
                const percent = totalItems > 0 ? Math.round((okItems / totalItems) * 100) : 0;

                return (
                  <div className="p-3 bg-[#0a0a0a] border border-[#181818] rounded mb-4">
                    <div className="flex justify-between items-center text-[10px] text-gray-400 font-mono mb-1.5">
                      <span>PROGRESSO INTEGRAL DE RECEBIMENTOS</span>
                      <span className="font-bold text-amber-500">
                        {okItems} de {totalItems} peças recebidas ({percent}%)
                      </span>
                    </div>
                    <div className="w-full h-2 bg-[#161616] rounded-full overflow-hidden">
                      <div
                        className={`h-full rounded-full transition-all duration-300 ${percent === 100 ? 'bg-green-500' : 'bg-amber-500'}`}
                        style={{ width: `${percent}%` }}
                      />
                    </div>
                  </div>
                );
              })()}

              {/* SEARCH & FILTERS CONTROLS BAR */}
              <div className="flex flex-col md:flex-row items-stretch md:items-center gap-2 mb-4 bg-[#0a0a0a] border border-[#1a1a1a] p-2 rounded">
                <div className="relative flex-1">
                  <span className="absolute inset-y-0 left-0 pl-3 flex items-center text-gray-500">
                    <Search className="h-3.5 w-3.5" />
                  </span>
                  <input
                    type="text"
                    value={filterText}
                    onChange={(e) => setFilterText(e.target.value)}
                    placeholder="Filtrar por descrição, POS, Norma ou código de peça..."
                    className="w-full bg-[#111] text-gray-100 placeholder-gray-600 text-xs pl-9 pr-4 py-2 border border-[#222] focus:border-amber-500/40 focus:outline-none rounded font-mono"
                  />
                </div>

                <div className="flex items-center gap-1 overflow-x-auto select-none no-scrollbar">
                  {(['ALL', 'PEND', 'PARCIAL', 'SEMNF', 'OK'] as const).map((st) => (
                    <button
                      key={st}
                      onClick={() => setFilterStatus(st)}
                      className={`px-2.5 py-1.5 text-[10px] font-bold font-mono tracking-wider rounded border transition-colors cursor-pointer ${
                        filterStatus === st
                          ? 'bg-amber-500 text-black border-amber-500'
                          : 'bg-[#121212] border-[#222] text-gray-400 hover:text-gray-200'
                      }`}
                    >
                      {st === 'ALL' && 'TODOS'}
                      {st === 'PEND' && 'PENDENTES'}
                      {st === 'PARCIAL' && 'PARCIAIS'}
                      {st === 'SEMNF' && '⚠ SEM NF'}
                      {st === 'OK' && 'RECEBIDOS'}
                    </button>
                  ))}
                </div>

                <button
                  onClick={() => openBatchModal(activeProj.id)}
                  className="px-4 py-1.5 bg-[#141517] hover:bg-[#1a1005] border border-[#302008] text-amber-500 text-[10px] font-bold font-mono tracking-wider rounded cursor-pointer transition-colors shadow shrink-0"
                >
                  📦 LANÇAR NF EM LOTE
                </button>
              </div>

              {/* RENDER DYNAMIC SUBPROJECTS & TABLES */}
              <div className="space-y-4">
                {activeProj.subprojetos.map((sub, sIdx) => {
                  const filteredItems = sub.items.filter((item) => {
                    const searchLower = filterText.toLowerCase();
                    const txtMatch =
                      !filterText ||
                      item.descricao.toLowerCase().includes(searchLower) ||
                      (item.pos || '').toLowerCase().includes(searchLower) ||
                      (item.des || '').toLowerCase().includes(searchLower) ||
                      (item.req || '').toLowerCase().includes(searchLower) ||
                      (item.po || '').toLowerCase().includes(searchLower) ||
                      (item.desenho || '').toLowerCase().includes(searchLower) ||
                      (item.nr || '').toLowerCase().includes(searchLower) ||
                      (item.material || '').toLowerCase().includes(searchLower) ||
                      (item.dimensao || '').toLowerCase().includes(searchLower);

                    let statusMatch = true;
                    if (filterStatus === 'PEND') statusMatch = item.status === 'PEND';
                    if (filterStatus === 'PARCIAL') statusMatch = item.status === 'PARCIAL';
                    if (filterStatus === 'SEMNF') statusMatch = isItemSemNF(item);
                    if (filterStatus === 'OK') statusMatch = item.status === 'OK';

                    return txtMatch && statusMatch;
                  });

                  if (filteredItems.length === 0) return null;

                  const isFolded = !!foldedSubs[sub.id];

                  const totalQtdSub = filteredItems.reduce((acc, i) => acc + i.qtd, 0);
                  const totalRecSub = filteredItems.reduce((acc, i) => acc + i.qtdRecebida, 0);
                  const totalSaldoSub = Math.max(totalQtdSub - totalRecSub, 0);

                  // Cyclical coloring class
                  const colorIndexClass = `sc${sIdx % 8}`;

                  return (
                    <div
                      key={sub.id}
                      className="border border-[#141414] rounded overflow-hidden"
                    >
                      {/* Subproject Banner Header */}
                      <div
                        onClick={() => {
                          setFoldedSubs((prev) => ({
                            ...prev,
                            [sub.id]: !prev[sub.id],
                          }));
                        }}
                        className={`flex items-center justify-between p-2.5 bg-[#0a0a0a] border-b border-[#141414] cursor-pointer hover:bg-[#121212] select-none`}
                        style={{ borderLeft: `3px solid ${getClientColor(activeProj.cliente)}` }}
                      >
                        <div className="flex items-center gap-2 min-w-0">
                          <ChevronRight
                            className={`h-4 w-4 text-gray-500 transition-transform ${isFolded ? '' : 'rotate-90'}`}
                          />
                          <h3 className="text-xs font-bold font-mono tracking-wide text-amber-500 truncate">
                            {sub.nome}
                          </h3>
                          {sub.nr && (
                            <span className="text-[10px] text-gray-500 font-mono font-bold shrink-0">
                              [{sub.nr}]
                            </span>
                          )}
                        </div>

                        <div className="flex items-center gap-2 shrink-0">
                          <span className="text-[10px] font-mono bg-[#141414] text-gray-400 px-2 py-0.5 rounded">
                            {filteredItems.filter((i) => i.status === 'OK').length}/{filteredItems.length} OK
                          </span>
                        </div>
                      </div>

                      {/* Content Table */}
                      {!isFolded && (
                        <div className="overflow-x-auto no-scrollbar">
                          <table className="w-full text-left border-collapse table-fixed select-none">
                            <thead>
                              <tr className="bg-[#0b0b0b] text-[9px] font-mono text-gray-500 uppercase tracking-wider border-b border-[#141414]">
                                <th className="p-2 w-16 sticky left-0 bg-[#0b0b0b] font-bold">POS</th>
                                <th className="p-2 w-48 font-bold">DESCRIÇÃO DO ITEM</th>
                                <th className="p-2 w-28 font-bold">CÓDIGO</th>
                                <th className="p-2 w-24 font-bold">DESENHO / NR</th>
                                <th className="p-2 w-24 font-bold">MATERIAL</th>
                                <th className="p-2 w-32 font-bold">DIMENSÃO</th>
                                <th className="p-2 w-16 text-right font-bold">PEDIDO</th>
                                <th className="p-2 w-16 text-right font-bold">RECEBIDO</th>
                                <th className="p-2 w-16 text-right font-bold">SALDO</th>
                                <th className="p-2 w-20 text-center font-bold">STATUS</th>
                                <th className="p-2 w-48 font-bold">NOTAS FISCAIS</th>
                              </tr>
                            </thead>
                            <tbody className="divide-y divide-[#121212]">
                              {filteredItems.map((item) => {
                                const balance = Math.max(item.qtd - item.qtdRecebida, 0);
                                const isSemNF = isItemSemNF(item);

                                // Distinct state colors
                                let itemBgColorClass = 'hover:bg-[#121212]/50';
                                if (item.status === 'OK' && isSemNF) {
                                  itemBgColorClass = 'bg-amber-950/15 hover:bg-amber-950/20';
                                } else if (item.status === 'OK') {
                                  itemBgColorClass = 'bg-green-950/10 hover:bg-green-950/15';
                                } else if (item.status === 'PARCIAL') {
                                  itemBgColorClass = 'bg-orange-950/10 hover:bg-orange-950/15';
                                }

                                // Avoid duplicates in rendering list
                                const uniqueNfs: NF[] = [];
                                const nfTracker = new Set<string>();
                                (item.nfs || []).forEach((n) => {
                                  const label = `${n.numero}|${n.qtd}`;
                                  if (!nfTracker.has(label)) {
                                    nfTracker.add(label);
                                    uniqueNfs.push(n);
                                  }
                                });

                                return (
                                  <tr
                                    key={item.id}
                                    className={`text-[11px] transition-colors ${itemBgColorClass}`}
                                  >
                                    <td className="p-2 font-mono text-gray-500 font-semibold truncate sticky left-0 bg-[#090909]">
                                      {item.pos || item.des || '—'}
                                    </td>
                                    <td className="p-2 font-medium truncate text-gray-200" title={item.descricao}>
                                      {item.descricao}
                                    </td>
                                    <td className="p-2 font-mono text-gray-400 truncate text-[10px]">
                                      {item.po || item.req || '—'}
                                    </td>
                                    <td className="p-2 font-mono text-amber-500/80 truncate text-[10px]">
                                      {item.desenho || item.nr || '—'}
                                    </td>
                                    <td className="p-2 truncate text-gray-400">
                                      {item.material || '—'}
                                    </td>
                                    <td className="p-2 truncate text-gray-400 font-mono text-[10px]">
                                      {item.dimensao || '—'}
                                    </td>
                                    <td className="p-2 font-mono text-right text-gray-100 font-bold">
                                      {item.qtd}
                                    </td>
                                    <td className="p-2 font-mono text-right text-green-400 font-bold">
                                      {item.qtdRecebida}
                                    </td>
                                    <td
                                      className={`p-2 font-mono text-right font-bold ${
                                        balance > 0 ? 'text-red-400' : 'text-green-500'
                                      }`}
                                    >
                                      {balance}
                                    </td>
                                    <td className="p-2 text-center">
                                      {item.status === 'OK' && !isSemNF ? (
                                        <button
                                          onClick={() => openSingleNfModal(activeProj.id, sub.id, item.id)}
                                          className="px-1.5 py-0.5 rounded text-[8.5px] font-mono font-bold bg-green-950 text-green-400 border border-green-700/30 cursor-pointer"
                                        >
                                          ✓ OK
                                        </button>
                                      ) : item.status === 'OK' && isSemNF ? (
                                        <button
                                          onClick={() => openSingleNfModal(activeProj.id, sub.id, item.id)}
                                          className="px-1.5 py-0.5 rounded text-[8.5px] font-mono font-bold bg-amber-950 text-amber-400 border border-amber-700/30 cursor-pointer"
                                          title="Item recebido porém Nota Fiscal ausente"
                                        >
                                          ⚠ S/NF
                                        </button>
                                      ) : item.status === 'PARCIAL' ? (
                                        <button
                                          onClick={() => openSingleNfModal(activeProj.id, sub.id, item.id)}
                                          className="px-1.5 py-0.5 rounded text-[8.5px] font-mono font-bold bg-orange-950/70 text-orange-400 border border-orange-800/40 cursor-pointer"
                                        >
                                          ⬤ PARCIAL
                                        </button>
                                      ) : (
                                        <button
                                          onClick={() => openSingleNfModal(activeProj.id, sub.id, item.id)}
                                          className="px-1.5 py-0.5 rounded text-[8.5px] font-mono font-bold bg-[#111] text-gray-500 hover:text-gray-300 border border-[#222] cursor-pointer"
                                        >
                                          — PENDENTE
                                        </button>
                                      )}
                                    </td>
                                    <td className="p-2">
                                      <div className="flex flex-wrap items-center gap-1">
                                        {uniqueNfs.map((nf) => (
                                          <div
                                            key={nf.id}
                                            onClick={() =>
                                              showNfDetails(nf, activeProj.id, sub.id, item.id, item.descricao)
                                            }
                                            className="px-1.5 py-0.5 rounded bg-[#161616] border border-[#262626] hover:bg-[#202020] cursor-pointer text-[9.5px] font-mono text-gray-400 flex items-center gap-1 shrink-0 transition-colors"
                                          >
                                            <span>
                                              {nf.numero}
                                              {nf.qtd > 0 ? ` (${nf.qtd})` : ''}
                                            </span>
                                            <span
                                              onClick={(e) => {
                                                e.stopPropagation();
                                                removeSingleNf(activeProj.id, sub.id, item.id, nf.id);
                                              }}
                                              className="ml-1 text-red-500 font-bold hover:text-red-400 cursor-pointer text-[11px]"
                                            >
                                              ×
                                            </span>
                                          </div>
                                        ))}

                                        <button
                                          onClick={() => openSingleNfModal(activeProj.id, sub.id, item.id)}
                                          className="px-1.5 py-0.5 rounded border border-dashed border-[#222] text-[#555] hover:border-amber-500/40 hover:text-amber-500 text-[9.5px] cursor-pointer bg-transparent transition-all"
                                        >
                                          + NF
                                        </button>
                                      </div>
                                    </td>
                                  </tr>
                                );
                              })}

                              {/* Table Under-Soma Total Line */}
                              <tr className="bg-[#0e0e0e] text-[10px] font-mono font-bold text-gray-400">
                                <td colSpan={6} className="p-2 text-left uppercase tracking-wider">
                                  TOTAL DOS SALDOS DO SUBGRUPO:
                                </td>
                                <td className="p-2 text-right">{totalQtdSub}</td>
                                <td className="p-2 text-right text-green-500">{totalRecSub}</td>
                                <td className={`p-2 text-right ${totalSaldoSub > 0 ? 'text-red-400' : 'text-green-500'}`}>
                                  {totalSaldoSub}
                                </td>
                                <td colSpan={2} className="p-2" />
                              </tr>
                            </tbody>
                          </table>
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          )}
        </section>
      </main>

      {/* ────────────────────────────────────────────────────────
          MODALS COMPONENT LAYER
          ──────────────────────────────────────────────────────── */}
      <AnimatePresence>
        
        {/* MODAL: SINGLE NOTE FISCAL LAUNCHER */}
        {modalNf?.isOpen && (() => {
          const proj = projetos.find((p) => p.id === modalNf.projectId);
          const sub = proj?.subprojetos.find((s) => s.id === modalNf.subId);
          const item = sub?.items.find((i) => i.id === modalNf.itemId);
          if (!item) return null;

          const balanceRemaining = Math.max(item.qtd - item.qtdRecebida, 0);

          return (
            <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
              <motion.div
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.95 }}
                className="w-full max-w-md bg-[#0f0f0f] border border-[#212121] rounded-lg overflow-hidden shadow-2xl p-5"
              >
                <div className="flex justify-between items-center border-b border-[#222] pb-3 mb-4">
                  <h3 className="text-xs font-bold font-mono tracking-widest text-[#ebebeb] uppercase flex items-center gap-2">
                    <span className="p-1 rounded bg-[#1c1c1c] text-[#f59e0b]">✓</span>
                    Lançar Recebimento de Item
                  </h3>
                  <button
                    onClick={() => setModalNf(null)}
                    className="p-1 rounded hover:bg-[#1a1a1a] text-gray-500 hover:text-gray-300"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                {/* Scope contextual block */}
                <div className="p-3 bg-[#080808] border border-[#1a1a1a] rounded mb-4 text-xs font-mono">
                  <h4 className="text-amber-500 font-bold leading-relaxed">{item.descricao}</h4>
                  <div className="grid grid-cols-3 gap-2 mt-2 pt-2 border-t border-[#121212] text-center">
                    <div>
                      <span className="text-[9px] text-gray-500 block uppercase">Pedido</span>
                      <strong className="text-gray-200 text-sm">{item.qtd}</strong>
                    </div>
                    <div>
                      <span className="text-[9px] text-gray-500 block uppercase">Recebido</span>
                      <strong className="text-green-500 text-sm">{item.qtdRecebida}</strong>
                    </div>
                    <div>
                      <span className="text-[9px] text-gray-500 block uppercase">Saldo</span>
                      <strong className={`text-sm ${balanceRemaining > 0 ? 'text-red-400' : 'text-green-500'}`}>
                        {balanceRemaining}
                      </strong>
                    </div>
                  </div>
                </div>

                <div className="space-y-3 font-mono">
                  <div>
                    <label className="block text-[10px] text-gray-500 uppercase font-bold mb-1">
                      Número do Documento (NF / Romaneio)
                    </label>
                    <div className="flex gap-1.5">
                      <input
                        type="text"
                        value={nfNumero}
                        onChange={(e) => setNfNumero(e.target.value)}
                        placeholder="Ex: 5003512"
                        className="flex-1 bg-[#141414] border border-[#2a2a2a] rounded px-3 py-1.5 text-xs text-gray-100 placeholder-gray-600 focus:outline-none focus:border-amber-500"
                      />
                      <button
                        onClick={() => setNfNumero('S/NF')}
                        className="px-3 bg-amber-500/10 border border-amber-600/30 hover:bg-amber-500/20 text-amber-500 text-[10px] font-bold rounded cursor-pointer"
                      >
                        ⚠ SEM NF
                      </button>
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-2">
                    <div>
                      <label className="block text-[10px] text-gray-500 uppercase font-bold mb-1">
                        Qtd Recebida nesta NF
                      </label>
                      <input
                        type="number"
                        value={nfQtd}
                        onChange={(e) => setNfQtd(Math.max(Number(e.target.value) || 0, 0))}
                        min="1"
                        className="w-full bg-[#141414] border border-[#2a2a2a] rounded px-3 py-1.5 text-xs text-gray-100 focus:outline-none focus:border-amber-500"
                      />
                    </div>

                    <div>
                      <label className="block text-[10px] text-gray-500 uppercase font-bold mb-1">
                        Data de Recebimento
                      </label>
                      <input
                        type="date"
                        value={nfData}
                        onChange={(e) => setNfData(e.target.value)}
                        className="w-full bg-[#141414] border border-[#2a2a2a] rounded px-3 py-1.5 text-xs text-gray-100 focus:outline-none focus:border-amber-500"
                      />
                    </div>
                  </div>

                  <div>
                    <label className="block text-[10px] text-gray-500 uppercase font-bold mb-1">
                      Observações adicionais (Opcional)
                    </label>
                    <input
                      type="text"
                      value={nfObs}
                      onChange={(e) => setNfObs(e.target.value)}
                      placeholder="Ex: Entrega parcial do lote"
                      className="w-full bg-[#141414] border border-[#2a2a2a] rounded px-3 py-1.5 text-xs text-gray-100 placeholder-gray-600 focus:outline-none focus:border-amber-500"
                    />
                  </div>
                </div>

                <div className="flex items-center justify-end gap-2 mt-5 pt-3 border-t border-[#1e1e1e]">
                  <button
                    onClick={() => setModalNf(null)}
                    className="px-4 py-1.5 bg-[#171717] hover:bg-[#202020] text-gray-400 text-xs rounded transition-colors font-mono cursor-pointer"
                  >
                    CANCELAR
                  </button>
                  <button
                    onClick={confirmSingleNf}
                    className="px-4 py-1.5 bg-amber-500 hover:bg-amber-600 text-black text-xs font-bold rounded transition-colors font-mono cursor-pointer"
                  >
                    CONFIGURAR RECEBIMENTO
                  </button>
                </div>
              </motion.div>
            </div>
          );
        })()}

        {/* MODAL: BATCH ALLOCATION SYSTEM (LOTE) */}
        {modalLote?.isOpen && (() => {
          const proj = projetos.find((p) => p.id === modalLote.projectId);
          if (!proj) return null;

          // Filter internal batch collection locally based on lowercase input
          const targetFilter = loteBusca.toLowerCase();
          const itemsToRender: { id: string; code: string; desc: string; max: number }[] = [];

          proj.subprojetos.forEach((sub) => {
            sub.items.forEach((item) => {
              const remaining = Math.max(item.qtd - item.qtdRecebida, 0);
              if (remaining > 0) {
                const matchText =
                  item.descricao.toLowerCase().includes(targetFilter) ||
                  (item.req || '').toLowerCase().includes(targetFilter) ||
                  (item.po || '').toLowerCase().includes(targetFilter);

                if (matchText) {
                  itemsToRender.push({
                    id: item.id,
                    code: item.req || item.po || '—',
                    desc: item.descricao,
                    max: remaining,
                  });
                }
              }
            });
          });

          const totalSelectedCount = Object.keys(loteSelection).filter((k) => loteSelection[k].selected).length;

          return (
            <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/85 backdrop-blur-sm">
              <motion.div
                initial={{ opacity: 0, y: 15 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: 15 }}
                className="w-full max-w-2xl bg-[#0f0f0f] border border-[#212121] rounded-lg overflow-hidden shadow-2xl p-5 flex flex-col max-h-[85vh]"
              >
                <div className="flex justify-between items-center border-b border-[#222] pb-3 mb-4 shrink-0">
                  <h3 className="text-xs font-bold font-mono tracking-widest text-[#ebebeb] uppercase flex items-center gap-2">
                    <span className="p-1 rounded bg-[#1c1c1c] text-[#f59e0b]">📦</span>
                    Lançar Lote de Notas Fiscais
                  </h3>
                  <button
                    onClick={() => setModalLote(null)}
                    className="p-1 rounded hover:bg-[#1a1a1a] text-gray-500 hover:text-gray-300"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-3 mb-3 shrink-0 font-mono">
                  <div>
                    <label className="block text-[10px] text-gray-500 uppercase font-bold mb-1">
                      Número da Nota / Romaneio Geral
                    </label>
                    <input
                      type="text"
                      value={loteNfNumero}
                      onChange={(e) => setLoteNfNumero(e.target.value)}
                      placeholder="Ex: NF-500412"
                      className="w-full bg-[#141414] border border-[#2a2a2a] rounded px-3 py-1.5 text-xs text-gray-100 placeholder-gray-600 focus:outline-none focus:border-amber-500"
                    />
                  </div>

                  <div>
                    <label className="block text-[10px] text-gray-500 uppercase font-bold mb-1">Data de Emissão</label>
                    <input
                      type="date"
                      value={loteNfData}
                      onChange={(e) => setLoteNfData(e.target.value)}
                      className="w-full bg-[#141414] border border-[#2a2a2a] rounded px-3 py-1.5 text-xs text-gray-100 focus:outline-none focus:border-amber-500"
                    />
                  </div>
                </div>

                {/* Filter and toggle check list info */}
                <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2 mb-3 shrink-0">
                  <div className="relative flex-1">
                    <span className="absolute inset-y-0 left-0 pl-3 flex items-center text-gray-500">
                      <Search className="h-3.5 w-3.5" />
                    </span>
                    <input
                      type="text"
                      value={loteBusca}
                      onChange={(e) => setLoteBusca(e.target.value)}
                      placeholder="Buscar por descrição ou código nesta lista..."
                      className="w-full bg-[#111] text-gray-100 placeholder-gray-600 text-xs pl-9 pr-4 py-1.5 border border-[#222] focus:border-amber-500/40 focus:outline-none rounded font-mono"
                    />
                  </div>

                  <div className="flex items-center gap-2 font-mono text-[10px] tracking-wide shrink-0">
                    <button
                      onClick={() => toggleAllBatchItems(true)}
                      className="px-2 py-1 bg-[#161616] hover:bg-[#202020] border border-[#2a2a2a] text-gray-300 rounded cursor-pointer"
                    >
                      Selecionar Todos
                    </button>
                    <button
                      onClick={() => toggleAllBatchItems(false)}
                      className="px-2 py-1 bg-[#161616] hover:bg-[#202020] border border-[#2a2a2a] text-gray-300 rounded cursor-pointer"
                    >
                      Limpar Seleção
                    </button>
                  </div>
                </div>

                {/* Main list container box */}
                <div className="flex-1 overflow-y-auto border border-[#1b1b1b] bg-[#090909] rounded p-1 space-y-1">
                  {itemsToRender.length === 0 ? (
                    <div className="py-12 text-center text-xs text-gray-500 italic">
                      Nenhum saldo pendente encontrado para este filtro.
                    </div>
                  ) : (
                    itemsToRender.map((it) => {
                      const selMeta = loteSelection[it.id] || { selected: false, qtd: 0 };

                      return (
                        <div
                          key={it.id}
                          onClick={() => {
                            setLoteSelection((prev) => ({
                              ...prev,
                              [it.id]: {
                                ...prev[it.id],
                                selected: !prev[it.id].selected,
                              },
                            }));
                          }}
                          className={`flex items-center justify-between p-2 rounded cursor-pointer transition-colors border ${
                            selMeta.selected
                              ? 'bg-amber-500/5 border-amber-500/30'
                              : 'bg-transparent border-transparent hover:bg-[#111]'
                          }`}
                        >
                          <div className="flex items-center gap-3 min-w-0 pr-3">
                            <input
                              type="checkbox"
                              checked={selMeta.selected}
                              onChange={() => {}} // handled by row div onClick
                              className="accent-amber-500 shrink-0"
                            />
                            <div className="min-w-0">
                              <p className="text-xs font-semibold text-gray-200 truncate">{it.desc}</p>
                              <p className="text-[10px] text-gray-500 mt-0.5 font-mono">
                                Código: {it.code} &nbsp;·&nbsp; Saldo Pendente: {it.max}
                              </p>
                            </div>
                          </div>

                          <div className="flex items-center gap-2 shrink-0 font-mono">
                            <span className="text-[9px] text-gray-500 block uppercase">Lançar:</span>
                            <input
                              type="number"
                              value={selMeta.qtd}
                              min="1"
                              max={it.max}
                              onClick={(e) => e.stopPropagation()}
                              onChange={(e) => {
                                const parseIn = Math.min(
                                  Math.max(Number(e.target.value) || 1, 1),
                                  it.max
                                );
                                setLoteSelection((prev) => ({
                                  ...prev,
                                  [it.id]: {
                                    ...prev[it.id],
                                    qtd: parseIn,
                                  },
                                }));
                              }}
                              className="w-16 bg-[#141414] border border-[#2a2a2a] rounded px-1.5 py-1 text-center text-xs text-amber-500 font-bold focus:outline-none"
                            />
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>

                <div className="flex items-center justify-between mt-4 border-t border-[#1e1e1e] pt-4 shrink-0 font-mono">
                  <span className="text-[10px] text-gray-500">
                    Selecionados:{' '}
                    <strong className="text-amber-500 text-xs">{totalSelectedCount}</strong>
                  </span>
                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => setModalLote(null)}
                      className="px-4 py-1.5 bg-[#171717] hover:bg-[#202020] text-gray-400 text-xs rounded transition-colors cursor-pointer"
                    >
                      CANCELAR
                    </button>
                    <button
                      onClick={confirmBatchNf}
                      className="px-4 py-1.5 bg-amber-500 hover:bg-amber-600 text-black text-xs font-bold rounded transition-colors cursor-pointer"
                    >
                      LANÇAR TODOS SELECIONADOS
                    </button>
                  </div>
                </div>
              </motion.div>
            </div>
          );
        })()}

        {/* MODAL: DETALHES DA NOTA FISCAL (Viewer/Remover) */}
        {modalNfDetalhe?.isOpen && (() => {
          const { nf, itemDesc } = modalNfDetalhe;
          const formattedDate = nf.data
            ? new Date(nf.data + 'T12:00:00').toLocaleDateString('pt-BR')
            : 'S/DATA';

          return (
            <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
              <motion.div
                initial={{ opacity: 0, scale: 0.95 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.95 }}
                className="w-full max-w-sm bg-[#0f0f0f] border border-[#212121] rounded-lg overflow-hidden shadow-2xl p-5"
              >
                <div className="flex justify-between items-center border-b border-[#222] pb-3 mb-4 font-mono">
                  <h3 className="text-xs font-bold text-amber-400 uppercase tracking-widest">
                    Detalhe do Lançamento
                  </h3>
                  <button
                    onClick={() => setModalNfDetalhe(null)}
                    className="p-1 rounded hover:bg-[#1a1a1a] text-gray-500"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                <div className="space-y-4 font-mono text-xs">
                  <div className="p-3 bg-[#080808] border border-[#1b1b1b] rounded">
                    <p className="text-[9px] text-[#555] uppercase font-bold mb-1">Item Associado</p>
                    <p className="text-gray-300 font-semibold leading-relaxed">{itemDesc}</p>
                  </div>

                  <div className="grid grid-cols-2 gap-2 text-center">
                    <div className="p-2.5 bg-[#080808] border border-[#1b1b1b] rounded">
                      <p className="text-[9px] text-[#555] uppercase font-bold mb-1">Número NF</p>
                      <p className="text-amber-500 font-bold text-lg">{nf.numero}</p>
                    </div>
                    <div className="p-2.5 bg-[#080808] border border-[#1b1b1b] rounded">
                      <p className="text-[9px] text-[#555] uppercase font-bold mb-1">Qtd Entregue</p>
                      <p className="text-green-400 font-bold text-lg">{nf.qtd}</p>
                    </div>
                  </div>

                  <div className="p-2.5 bg-[#080808] border border-[#1b1b1b] rounded">
                    <p className="text-[9px] text-[#555] uppercase font-bold mb-1">Data Lançamento</p>
                    <p className="text-gray-300 font-semibold">{formattedDate}</p>
                  </div>

                  {nf.obs && (
                    <div className="p-3 bg-[#111111]/80 border border-[#212121] rounded text-[#888] italic leading-relaxed">
                      📝 {nf.obs}
                    </div>
                  )}
                </div>

                <div className="flex items-center justify-between gap-2 mt-5 pt-4 border-t border-[#1c1c1c] font-mono">
                  <button
                    onClick={() => {
                      if (confirm('Deseja realmente remover este lançamento de recebimento? O saldo do material será restaurado.')) {
                        removeSingleNf(
                          modalNfDetalhe.projId,
                          modalNfDetalhe.subId,
                          modalNfDetalhe.itemId,
                          nf.id
                        );
                      }
                    }}
                    className="px-3 py-1.5 rounded bg-red-950/20 text-red-500 hover:bg-red-950/50 border border-red-900/30 text-[10px] cursor-pointer"
                  >
                    Excluir NF
                  </button>
                  <button
                    onClick={() => setModalNfDetalhe(null)}
                    className="px-4 py-1.5 bg-[#171717] text-gray-400 text-xs rounded hover:bg-[#202020] cursor-pointer"
                  >
                    FECHAR
                  </button>
                </div>
              </motion.div>
            </div>
          );
        })()}

        {/* MODAL: EXCEL SHEET PICKER (Aba Selector) */}
        {sheetPicker?.isOpen && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/90 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="w-full max-w-md bg-[#0f0f0f] border border-[#212121] rounded-lg p-5 flex flex-col max-h-[80vh]"
            >
              <h3 className="text-xs font-bold font-mono tracking-widest text-[#ebebeb] uppercase border-b border-[#222] pb-3 mb-3">
                📋 Importação Inteligente — Selecionar Abas
              </h3>
              <p className="text-[10px] text-gray-500 font-mono leading-relaxed mb-3">
                Planilha com <strong>{sheetPicker.allSheets.length}</strong> abas candidatas. Desmarque as desnecessárias (por exemplo, folhas de cálculo adjacentes) para efetuar um carregamento seguro e em alta velocidade.
              </p>

              {/* Checkbox checklist list container */}
              <div className="flex-1 overflow-y-auto border border-[#1b1b1b] bg-[#090909] rounded p-2 space-y-1 select-none">
                {sheetPicker.allSheets.map((sheetName) => (
                  <label
                    key={sheetName}
                    className="flex items-center gap-3 p-2 rounded hover:bg-[#111] cursor-pointer transition-colors"
                  >
                    <input
                      type="checkbox"
                      defaultChecked
                      data-sheet={sheetName}
                      className="accent-amber-500 text-black"
                    />
                    <span className="text-xs font-mono font-bold text-gray-300">{sheetName}</span>
                  </label>
                ))}
              </div>

              <div className="flex items-center justify-end gap-2 mt-4 pt-3 border-t border-[#1c1c1c] font-mono">
                <button
                  onClick={() => sheetPicker.onSelect([])}
                  className="px-4 py-2 bg-[#171717] hover:bg-[#202020] text-gray-400 text-xs rounded cursor-pointer"
                >
                  CANCELAR
                </button>
                <button
                  onClick={() => {
                    const checkboxes = document.querySelectorAll('[data-sheet]');
                    const checkedList: string[] = [];
                    checkboxes.forEach((cb: any) => {
                      if (cb.checked) {
                        checkedList.push(cb.getAttribute('data-sheet'));
                      }
                    });
                    sheetPicker.onSelect(checkedList);
                  }}
                  className="px-4 py-2 bg-amber-500 hover:bg-amber-600 text-black text-xs font-bold rounded cursor-pointer"
                >
                  IMPORTAR SELECIONADOS
                </button>
              </div>
            </motion.div>
          </div>
        )}

        {/* MODAL: MULTI-PROJECT EXPORT REGISTER DESIGN (🖨) */}
        {modalExportPdf && (() => {
          const activeClientList = projetos.filter((p) => p.cliente === currentClient);
          const filterLower = pdfSearchText.toLowerCase();
          const printedVisibleList = activeClientList.filter((p) =>
            p.nome.toLowerCase().includes(filterLower)
          );

          return (
            <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/85 backdrop-blur-sm">
              <motion.div
                initial={{ opacity: 0, y: 12 }}
                animate={{ opacity: 1, y: 0 }}
                exit={{ opacity: 0, y: 12 }}
                className="w-full max-w-lg bg-[#0f0f0f] border border-[#212121] rounded-lg overflow-hidden shadow-2xl p-5 flex flex-col max-h-[85vh]"
              >
                <div className="flex justify-between items-center border-b border-[#222] pb-3 mb-4 shrink-0">
                  <h3 className="text-xs font-bold font-mono tracking-widest text-purple-400 uppercase flex items-center gap-2">
                    <span>🖨</span>
                    Exportar Relatório PDF Unificado
                  </h3>
                  <button
                    onClick={() => setModalExportPdf(false)}
                    className="p-1 rounded hover:bg-[#1a1a1a] text-gray-500"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>

                {/* Filter and selection triggers */}
                <div className="flex items-center gap-2 mb-3 shrink-0">
                  <div className="relative flex-1">
                    <span className="absolute inset-y-0 left-0 pl-3 flex items-center text-gray-500">
                      <Search className="h-3 w-3.5" />
                    </span>
                    <input
                      type="text"
                      value={pdfSearchText}
                      onChange={(e) => setPdfSearchText(e.target.value)}
                      placeholder="Filtrar projetos por nome..."
                      className="w-full bg-[#111] text-gray-100 placeholder-gray-600 text-xs pl-9 pr-4 py-1.5 border border-[#222] focus:border-amber-500/40 focus:outline-none rounded font-mono"
                    />
                  </div>

                  <div className="flex gap-1.5 text-[10px] font-mono shrink-0 select-none">
                    <button
                      onClick={() => setPdfSelectedProjects(activeClientList.map((p) => p.id))}
                      className="px-2 py-1 bg-[#161616] text-gray-300 border border-[#2a2a2a] rounded cursor-pointer"
                    >
                      Todos
                    </button>
                    <button
                      onClick={() => setPdfSelectedProjects([])}
                      className="px-2 py-1 bg-[#161616] text-gray-300 border border-[#2a2a2a] rounded cursor-pointer"
                    >
                      Limpar
                    </button>
                  </div>
                </div>

                {/* Filter options choice */}
                <div className="p-3 bg-[#0d0d0d] border border-[#1b1b1b] rounded mb-3 shrink-0 font-mono text-[11px] text-gray-400 flex items-center justify-around">
                  <label className="flex items-center gap-1.5 cursor-pointer">
                    <input
                      type="radio"
                      name="pdfFilter"
                      checked={pdfFiltroStatus === 'TODOS'}
                      onChange={() => setPdfFiltroStatus('TODOS')}
                      className="accent-purple-400"
                    />
                    <span>Completo (Todas as Peças)</span>
                  </label>
                  <label className="flex items-center gap-1.5 cursor-pointer">
                    <input
                      type="radio"
                      name="pdfFilter"
                      checked={pdfFiltroStatus === 'PEND'}
                      onChange={() => setPdfFiltroStatus('PEND')}
                      className="accent-purple-400"
                    />
                    <span>Apenas Pendências</span>
                  </label>
                  <label className="flex items-center gap-1.5 cursor-pointer">
                    <input
                      type="radio"
                      name="pdfFilter"
                      checked={pdfFiltroStatus === 'OK'}
                      onChange={() => setPdfFiltroStatus('OK')}
                      className="accent-purple-400"
                    />
                    <span>Apenas Recebidos</span>
                  </label>
                </div>

                {/* Main scroll checked selection list */}
                <div className="flex-1 overflow-y-auto border border-[#1d1d1d] bg-[#090909] rounded p-1 space-y-1 select-none">
                  {printedVisibleList.length === 0 ? (
                    <div className="py-12 text-center text-xs text-gray-500 italic">
                      Nenhum projeto encontrado para esta listagem.
                    </div>
                  ) : (
                    printedVisibleList.map((p) => {
                      const sel = pdfSelectedProjects.includes(p.id);
                      const totalC = p.subprojetos.reduce((acc, s) => acc + s.items.length, 0);

                      return (
                        <div
                          key={p.id}
                          onClick={() => {
                            if (sel) {
                              setPdfSelectedProjects((prev) => prev.filter((id) => id !== p.id));
                            } else {
                              setPdfSelectedProjects((prev) => [...prev, p.id]);
                            }
                          }}
                          className={`flex items-center gap-3 p-2.5 rounded border transition-colors cursor-pointer ${
                            sel
                              ? 'bg-purple-900/5 border-purple-800/30 text-purple-400'
                              : 'bg-transparent border-transparent text-gray-400 hover:text-gray-200 hover:bg-[#111]'
                          }`}
                        >
                          <input
                            type="checkbox"
                            checked={sel}
                            onChange={() => {}} // handled by click container
                            className="accent-purple-400 shrink-0 select-none"
                          />
                          <div className="min-w-0 flex-1">
                            <p className="text-xs font-semibold text-gray-200 truncate">{p.nome}</p>
                            <p className="text-[10px] text-gray-500 mt-1 font-mono">
                              Total de Peças: {totalC} &nbsp;·&nbsp; Abas/Subs: {p.subprojetos.length}
                            </p>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>

                <div className="flex justify-between items-center mt-4 border-t border-[#1e1e1e] pt-4 shrink-0 font-mono">
                  <span className="text-[10px] text-gray-500">
                    Projetos selecionados:{' '}
                    <strong className="text-purple-400 text-xs">
                      {pdfSelectedProjects.length}
                    </strong>
                  </span>
                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => setModalExportPdf(false)}
                      className="px-4 py-2 bg-[#171717] hover:bg-[#202020] text-gray-400 text-xs rounded transition-colors cursor-pointer"
                    >
                      CANCELAR
                    </button>
                    <button
                      onClick={executeSelectedPdfPrint}
                      className="px-4 py-2 bg-purple-600 hover:bg-purple-700 text-white text-xs font-bold rounded transition-colors cursor-pointer flex items-center gap-1.5"
                    >
                      <Printer className="h-3 w-3" />
                      COMPILAR & IMPRIMIR PDF
                    </button>
                  </div>
                </div>
              </motion.div>
            </div>
          );
        })()}

        {/* MODAL: EXCLUIR PROJETO WARNING */}
        {modalDel && (
          <div className="fixed inset-0 z-[100] flex items-center justify-center p-4 bg-black/85 backdrop-blur-sm">
            <motion.div
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className="w-full max-w-sm bg-[#0f0f0f] border border-red-900/30 rounded-lg p-5 shadow-2xl"
            >
              <div className="flex justify-start items-center gap-2.5 mb-3 border-b border-[#222] pb-3 font-mono">
                <span className="text-red-500 text-xl font-bold">⚠</span>
                <h3 className="text-xs font-bold text-red-500 uppercase tracking-widest">
                  Excluir Projeto
                </h3>
              </div>
              <p className="text-xs text-gray-400 font-mono leading-relaxed mb-5">
                Deseja realmente excluir este projeto localmente do sistema? Todas as Notas Fiscais e recebimentos individuais vinculados a ele serão perdidos de forma permanente.
              </p>
              <div className="flex items-center justify-end gap-2 font-mono">
                <button
                  onClick={() => setModalDel(null)}
                  className="px-4 py-2 bg-[#171717] hover:bg-[#202020] text-gray-400 text-xs rounded cursor-pointer"
                >
                  CANCELAR
                </button>
                <button
                  onClick={confirmDeleteProject}
                  className="px-4 py-2 bg-red-600 hover:bg-red-700 text-white text-xs font-bold rounded cursor-pointer"
                >
                  SIM, EXCLUIR DEFINITIVAMENTE
                </button>
              </div>
            </motion.div>
          </div>
        )}

      </AnimatePresence>
    </div>
  );
}
