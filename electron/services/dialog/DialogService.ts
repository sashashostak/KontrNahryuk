/**
 * DialogService - Сервіс для роботи з системними діалогами
 *
 * Відповідальність:
 * - Відкриття діалогів вибору файлів
 * - Відкриття діалогів збереження файлів
 * - Відкриття діалогів вибору директорій
 */

import { dialog, BrowserWindow } from 'electron';
import { OpenDialogOptions, SaveDialogOptions } from '../../types/common.types';

export interface IDialogService {
  selectFile(options?: OpenDialogOptions, window?: BrowserWindow): Promise<{
    canceled: boolean;
    filePaths: string[];
  }>;
  selectDirectory(options?: { title?: string }, window?: BrowserWindow): Promise<string | null>;
  saveFile(options?: SaveDialogOptions, window?: BrowserWindow): Promise<string | null>;
  selectFolder(window?: BrowserWindow): Promise<{ filePath: string } | null>;
}

/**
 * Сервіс для роботи з Electron dialog API
 */
export class DialogService implements IDialogService {
  /**
   * Вибрати файл або файли
   * @param options Опції діалогу
   * @param window Вікно браузера (опціонально)
   * @returns Об'єкт з інформацією про вибрані файли
   */
  async selectFile(
    options?: OpenDialogOptions,
    window?: BrowserWindow
  ): Promise<{ canceled: boolean; filePaths: string[] }> {
    const dialogOptions: Electron.OpenDialogOptions = {
      title: options?.title || 'Оберіть файл',
      filters: options?.filters || [{ name: 'All Files', extensions: ['*'] }],
      properties: (options?.properties as any) || ['openFile']
    };

    const result = window
      ? await dialog.showOpenDialog(window, dialogOptions)
      : await dialog.showOpenDialog(dialogOptions);

    return {
      canceled: result.canceled,
      filePaths: result.filePaths || []
    };
  }

  /**
   * Вибрати директорію
   * @param options Опції діалогу
   * @param window Вікно браузера (опціонально)
   * @returns Шлях до обраної директорії або null
   */
  async selectDirectory(
    options?: { title?: string },
    window?: BrowserWindow
  ): Promise<string | null> {
    const dialogOptions: Electron.OpenDialogOptions = {
      properties: ['openDirectory'],
      title: options?.title || 'Оберіть директорію'
    };

    const result = window
      ? await dialog.showOpenDialog(window, dialogOptions)
      : await dialog.showOpenDialog(dialogOptions);

    return result.canceled ? null : result.filePaths[0];
  }

  /**
   * Зберегти файл
   * @param options Опції діалогу
   * @param window Вікно браузера (опціонально)
   * @returns Шлях для збереження або null
   */
  async saveFile(
    options?: SaveDialogOptions,
    window?: BrowserWindow
  ): Promise<string | null> {
    const dialogOptions: Electron.SaveDialogOptions = {
      defaultPath: options?.defaultPath || 'output.xlsx',
      filters: options?.filters || [
        { name: 'Excel Files', extensions: ['xlsx', 'xls'] },
        { name: 'All Files', extensions: ['*'] }
      ]
    };

    if (options?.title) {
      dialogOptions.title = options.title;
    }

    const result = window
      ? await dialog.showSaveDialog(window, dialogOptions)
      : await dialog.showSaveDialog(dialogOptions);

    return result.canceled ? null : result.filePath;
  }

  /**
   * Вибрати папку (альтернативний метод для selectDirectory)
   * @param window Вікно браузера (опціонально)
   * @returns Об'єкт з шляхом до папки або null
   */
  async selectFolder(window?: BrowserWindow): Promise<{ filePath: string } | null> {
    const result = window
      ? await dialog.showOpenDialog(window, { properties: ['openDirectory'] })
      : await dialog.showOpenDialog({ properties: ['openDirectory'] });

    return result.canceled ? null : { filePath: result.filePaths[0] };
  }

  /**
   * Вибрати Excel файл з конкретними фільтрами
   * @param window Вікно браузера (опціонально)
   * @returns Шлях до файлу або null
   */
  async selectExcelFile(window?: BrowserWindow): Promise<string | null> {
    const result = await this.selectFile(
      {
        title: 'Оберіть Excel файл з іменами',
        filters: [
          { name: 'Excel Files', extensions: ['xlsx', 'xls'] },
          { name: 'All Files', extensions: ['*'] }
        ],
        properties: ['openFile']
      },
      window
    );

    return result.canceled ? null : result.filePaths[0];
  }

  /**
   * Зберегти Word документ
   * @param suggestName Запропонована назва файлу
   * @param window Вікно браузера (опціонально)
   * @returns Шлях для збереження або null
   */
  async saveWordDocument(suggestName?: string, window?: BrowserWindow): Promise<string | null> {
    return this.saveFile(
      {
        defaultPath: suggestName || 'result.docx',
        filters: [
          { name: 'Word Documents', extensions: ['docx'] },
          { name: 'All Files', extensions: ['*'] }
        ]
      },
      window
    );
  }

  /**
   * Вибрати файл для збереження індексу бійців
   * @param window Вікно браузера (опціонально)
   * @returns Шлях для збереження або null
   */
  async saveIndexFile(window?: BrowserWindow): Promise<string | null> {
    return this.saveFile(
      {
        title: 'Оберіть місце збереження результату',
        defaultPath: 'Індекс_бійців.xlsx',
        filters: [{ name: 'Excel Files', extensions: ['xlsx'] }]
      },
      window
    );
  }
}
