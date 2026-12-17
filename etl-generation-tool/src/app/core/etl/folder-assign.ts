import { ModuleId } from '../models/etl.models';

/** Modules whose upload cards also have a "Select folder" button (their report uploads are otherwise single files only). */
export const FOLDER_SELECT_MODULES: ReadonlySet<ModuleId> = new Set<ModuleId>(['resident', 'roommate', 'lease-charges', 'security-deposit', 'charges-prepayments']);
