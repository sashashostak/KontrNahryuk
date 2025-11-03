/**
 * DialogHandler - IPC обробник для діалогів вибору файлів/папок
 *
 * Відповідальність:
 * - Обробка dialog:save, dialog:save-file, dialog:select-file, dialog:select-folder
 * - Обробка batch:select-directory, batch:select-output-file, batch:select-excel-file
 */

import { IpcMain, BrowserWindow } from 'electron';
import { IIPCHandler } from './IIPCHandler';
import { DialogService } from '../services/dialog/DialogService';
import { OpenDialogOptions, SaveDialogOptions } from '../types/common.types';

/**
 * Handler для діалогів вибору файлів та папок
 */
export class DialogHandler implements IIPCHandler {
  private dialogService: DialogService;

  constructor(dialogService: DialogService) {
    this.dialogService = dialogService;
  }

  /**
   * Зареєструвати IPC обробники
   */
  register(ipcMain: IpcMain): void {
    // Зберегти Word документ
    ipcMain.handle('dialog:save', async (e, { suggestName }) => {
      const window = BrowserWindow.fromWebContents(e.sender)!;
      return await this.dialogService.saveWordDocument(suggestName, window);
    });

    // Універсальний обробник для збереження файлів
    ipcMain.handle('dialog:save-file', async (e, options: SaveDialogOptions) => {
      const window = BrowserWindow.fromWebContents(e.sender)!;
      return await this.dialogService.saveFile(options, window);
    });

    // Вибір файлу з параметрами (універсальний метод)
    ipcMain.handle('dialog:select-file', async (_, options: OpenDialogOptions) => {
      return await this.dialogService.selectFile(options);
    });

    // Вибір папки
    ipcMain.handle('dialog:select-folder', async (e) => {
      const window = BrowserWindow.fromWebContents(e.sender)!;
      return await this.dialogService.selectFolder(window);
    });

    // Вибір директорії (batch)
    ipcMain.handle('batch:select-directory', async () => {
      return await this.dialogService.selectDirectory({ title: 'Оберіть директорію з Excel файлами' });
    });

    // Вибір файлу для збереження результату (batch)
    ipcMain.handle('batch:select-output-file', async () => {
      return await this.dialogService.saveIndexFile();
    });

    // Вибір Excel файлу з іменами (batch)
    ipcMain.handle('batch:select-excel-file', async () => {
      return await this.dialogService.selectExcelFile();
    });

    console.log('[DialogHandler] Registered handlers: dialog:save, dialog:save-file, dialog:select-file, dialog:select-folder, batch:select-*');
  }
}
