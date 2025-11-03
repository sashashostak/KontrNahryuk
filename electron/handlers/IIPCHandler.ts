/**
 * IIPCHandler - Базовий інтерфейс для всіх IPC обробників
 *
 * Кожен handler клас повинен реалізовувати цей інтерфейс
 * та зареєструвати свої обробники через метод register()
 */

import { IpcMain } from 'electron';

/**
 * Базовий інтерфейс для IPC handler класів
 */
export interface IIPCHandler {
  /**
   * Зареєструвати всі IPC обробники цього handler'a
   * @param ipcMain IpcMain екземпляр з Electron
   */
  register(ipcMain: IpcMain): void;
}
