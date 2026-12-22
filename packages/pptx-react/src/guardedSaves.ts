import type { PresentationHandle } from '@betteroffice/pptx';

export const guardedSaves = new WeakMap<PresentationHandle, PresentationHandle['save']>();
