/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export interface NF {
  id: string;
  numero: string;
  qtd: number;
  data: string;
  obs?: string;
}

export interface ProjectItem {
  id: string;
  req?: string;
  po?: string;
  pos?: string;
  des?: string;
  qtd: number;
  descricao: string;
  desenho?: string;
  nr?: string;
  material?: string;
  dimensao?: string;
  os?: string;
  nfs: NF[];
  qtdRecebida: number;
  status: 'OK' | 'PARCIAL' | 'PEND';
}

export interface SubProject {
  id: string;
  nome: string;
  nr: string;
  items: ProjectItem[];
}

export interface Project {
  id: string;
  cliente: 'NG' | 'DEDINI' | 'HYDROCON';
  nome: string;
  os: string;
  subprojetos: SubProject[];
}

export interface AppState {
  projetos: Project[];
}
