/**
 * ProcessHandler - IPC обробник для Python процесів
 *
 * Відповідальність:
 * - Обробка process:dodatok10 запитів
 * - Обробка process:zbd запитів
 * - Обробка process:zbd-check запитів
 * - Обробка process:shtat-slice запитів
 */

import { IpcMain } from 'electron';
import { IIPCHandler } from './IIPCHandler';
import { PythonProcessManager } from '../services/python/PythonProcessManager';
import { PythonProcessOptions } from '../types/process.types';

/**
 * Handler для Python процесів обробки даних
 */
export class ProcessHandler implements IIPCHandler {
  private pythonProcessManager: PythonProcessManager;

  constructor(pythonProcessManager: PythonProcessManager) {
    this.pythonProcessManager = pythonProcessManager;
  }

  /**
   * Зареєструвати IPC обробники
   */
  register(ipcMain: IpcMain): void {
    // Обробка Додатку 10
    ipcMain.handle('process:dodatok10', async (_, options: PythonProcessOptions) => {
      console.log('[ProcessHandler] 🚀 Початок обробки Додатку 10...');
      return await this.pythonProcessManager.executeDodatok10(options);
    });

    // Обробка ЖБД
    ipcMain.handle('process:zbd', async (_, options: PythonProcessOptions) => {
      console.log('[ProcessHandler] 🚀 Початок обробки ЖБД...');
      return await this.pythonProcessManager.executeZBD(options);
    });

    // Перевірка ЖБД
    ipcMain.handle('process:zbd-check', async (_, options: PythonProcessOptions) => {
      console.log('[ProcessHandler] 🚀 Початок перевірки ЖБД...');
      return await this.pythonProcessManager.executeZBDCheck(options);
    });

    // Нарізка штатки
    ipcMain.handle('process:shtat-slice', async (_, options: PythonProcessOptions) => {
      console.log('[ProcessHandler] 🚀 Початок нарізки штатки...');
      return await this.pythonProcessManager.executeShtatSlice(options);
    });

    console.log('[ProcessHandler] Registered handlers: process:dodatok10, process:zbd, process:zbd-check, process:shtat-slice');
  }
}
