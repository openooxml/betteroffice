import type { Promisified } from '../../../../shared/office-session/types';
import type { CollaborationUpdateOrigin, DiagramSnapshot } from '../types';
import type { CollaborationResync, DiagramHandle, OpenDiagramOptions } from '../wasm/loader';

type Subscriptions = Pick<DiagramHandle, 'onUpdate' | 'onResync' | 'dispose'>;
type DiagramMethods = Omit<DiagramHandle, keyof Subscriptions | 'clientId'>;

export type AsyncDiagramSession = Promisified<DiagramMethods> & Subscriptions & {
  readonly clientId: number;
};

export interface DiagramMirror {
  readonly snapshot: DiagramSnapshot;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
}

export type DiagramWorkerMethods = Omit<DiagramMethods, 'renderPng'> & {
  open(bytes: Uint8Array, options: OpenDiagramOptions): DiagramMirror & { clientId: number };
  renderPng(target: Parameters<DiagramHandle['renderPng']>[0], scale?: number, abort?: MessagePort): Uint8Array;
};

export type DiagramEvents = {
  changed: DiagramMirror;
  update: { update: Uint8Array; origin: CollaborationUpdateOrigin };
  resync: CollaborationResync;
};

export const diagramOperations = {
  snapshot: 'read',
  masters: 'read',
  registerFont: 'change',
  layoutPage: 'read',
  exportPdf: 'read',
  exportSvg: 'read',
  pageLayers: 'read',
  validate: 'read',
  validatePage: 'read',
  setLayerVisible: 'change',
  clearLayerVisibility: 'change',
  hitTest: 'read',
  mediaBytes: 'read',
  setCellFormula: 'change',
  probeCellWrites: 'read',
  setCellFormulas: 'change',
  setShapeData: 'change',
  setControlHandle: 'change',
  moveShape: 'change',
  moveShapes: 'change',
  setShapeBounds: 'change',
  resizeLocPin: 'read',
  resizeShape: 'change',
  deleteShapes: 'change',
  reorderShape: 'change',
  reorderPage: 'change',
  addShape: 'change',
  addShapeWithText: 'change',
  addShapeTree: 'change',
  subtreeGlue: 'read',
  addConnector: 'change',
  addFreeConnector: 'change',
  addConnectedShape: 'change',
  setConnectorRoute: 'change',
  deleteShape: 'change',
  shapeText: 'read',
  setShapeText: 'change',
  save: 'read',
  canUndo: 'read',
  canRedo: 'read',
  undo: 'change',
  redo: 'change',
  encodeStateVector: 'read',
  encodeStateAsUpdate: 'read',
  encodeDiff: 'read',
  applyUpdate: 'change',
} as const satisfies Record<keyof Omit<DiagramMethods, 'renderPng'>, 'read' | 'change'>;

export const diagramOperationNames = Object.keys(diagramOperations) as Array<keyof typeof diagramOperations>;
