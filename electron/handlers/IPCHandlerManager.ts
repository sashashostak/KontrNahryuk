/**
 * IPCHandlerManager - Менеджер для централізованої реєстрації всіх IPC handlers
 *
 * Відповідальність:
 * - Створення всіх handler класів
 * - Реєстрація handlers через ipcMain
 * - Координація залежностей між handlers та сервісами
 */

import { IpcMain } from 'electron';
import { IIPCHandler } from './IIPCHandler';
import { OrderHandler } from './OrderHandler';
import { ProcessHandler } from './ProcessHandler';
import { DialogHandler } from './DialogHandler';
import { StorageHandler } from './StorageHandler';
import { PythonProcessManager } from '../services/python/PythonProcessManager';
import { StorageService } from '../services/storage/StorageService';
import { DialogService } from '../services/dialog/DialogService';

/**
 * Опції для створення IPCHandlerManager
 */
export interface IPCHandlerManagerOptions {
  pythonProcessManager: PythonProcessManager;
  storageService: StorageService;
  dialogService: DialogService;
}

/**
 * Менеджер для централізованої реєстрації всіх IPC handlers
 */
export class IPCHandlerManager {
  private handlers: IIPCHandler[] = [];
  private ipcMain: IpcMain;

  constructor(ipcMain: IpcMain, options: IPCHandlerManagerOptions) {
    this.ipcMain = ipcMain;

    // Створюємо всі handler класи
    this.handlers = [
      new OrderHandler(),
      new ProcessHandler(options.pythonProcessManager),
      new DialogHandler(options.dialogService),
      new StorageHandler(options.storageService)
    ];
  }

  /**
   * Зареєструвати всі IPC handlers
   */
  registerAll(): void {
    console.log('[IPCHandlerManager] Registering all IPC handlers...');

    for (const handler of this.handlers) {
      handler.register(this.ipcMain);
    }

    console.log(`[IPCHandlerManager] Successfully registered ${this.handlers.length} handler groups`);
  }
}
