/**
 * StorageHandler - IPC обробник для локального сховища
 *
 * Відповідальність:
 * - Обробка storage:getSetting
 * - Обробка storage:setSetting
 * - Обробка storage:addNote
 * - Обробка storage:listNotes
 */

import { IpcMain } from 'electron';
import { IIPCHandler } from './IIPCHandler';
import { StorageService } from '../services/storage/StorageService';

/**
 * Handler для роботи з локальним сховищем
 */
export class StorageHandler implements IIPCHandler {
  private storageService: StorageService;

  constructor(storageService: StorageService) {
    this.storageService = storageService;
  }

  /**
   * Зареєструвати IPC обробники
   */
  register(ipcMain: IpcMain): void {
    // Отримати налаштування
    ipcMain.handle('storage:getSetting', async (_, { key, fallback }) => {
      return await this.storageService.getSetting(key, fallback);
    });

    // Встановити налаштування
    ipcMain.handle('storage:setSetting', async (_, { key, value }) => {
      return await this.storageService.setSetting(key, value);
    });

    // Додати нотатку
    ipcMain.handle('storage:addNote', async (_, { text }) => {
      return await this.storageService.addNote(text);
    });

    // Отримати список нотаток
    ipcMain.handle('storage:listNotes', async () => {
      return await this.storageService.listNotes();
    });

    console.log('[StorageHandler] Registered handlers: storage:getSetting, storage:setSetting, storage:addNote, storage:listNotes');
  }
}
