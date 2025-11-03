/**
 * ExcelReader - Клас для читання Excel файлів
 *
 * Відповідальність:
 * - Читання ПІБ з колонки D Excel файлів
 * - Обробка кількох листів
 * - Валідація даних
 */

import * as xlsx from 'xlsx';
import * as fs from 'node:fs/promises';
import { ExcelName } from '../../types/order.types';

/**
 * Клас для читання Excel файлів та витягування ПІБ
 */
export class ExcelReader {
  /**
   * Прочитати ПІБ з колонки D Excel файлу
   * @param filePath Шлях до Excel файлу
   * @param sheetsCount Кількість листів для обробки (за замовчуванням 1)
   * @returns Список ПІБ з інформацією про листи
   */
  async readNamesFromColumnD(filePath: string, sheetsCount: number = 1): Promise<ExcelName[]> {
    try {
      const data = await fs.readFile(filePath);
      const workbook = xlsx.read(data, { type: 'buffer' });

      const names: ExcelName[] = [];
      const sheetsToProcess = Math.min(sheetsCount, workbook.SheetNames.length);

      console.log(`[Excel] Обробляємо перші ${sheetsToProcess} листів з ${workbook.SheetNames.length} доступних`);

      // Обробляємо вказану кількість листів
      for (let sheetIndex = 0; sheetIndex < sheetsToProcess; sheetIndex++) {
        const sheetName = workbook.SheetNames[sheetIndex];
        const sheet = workbook.Sheets[sheetName];

        console.log(`[Excel] Читання листа #${sheetIndex + 1}: "${sheetName}"`);

        let row = 2; // Починаємо з ДРУГОГО рядка (перший - заголовок "ПІБ")
        let sheetNamesCount = 0;

        while (true) {
          const cellAddress = `D${row}`; // Колонка D
          const cell = sheet[cellAddress];

          if (!cell || !cell.v) break; // Якщо комірка пуста, зупиняємося

          const value = String(cell.v).trim();
          // Пропускаємо заголовки (ПІБ, прізвище тощо)
          if (value && !value.match(/^(ПІБ|Прізвище|Імя|По-батькові)$/i)) {
            names.push({
              name: value,
              sheetName: sheetName,
              sheetIndex: sheetIndex
            });
            sheetNamesCount++;
          }

          row++;
        }

        console.log(`[Excel] Лист "${sheetName}": знайдено ${sheetNamesCount} ПІБ`);
      }

      console.log(`[Excel] Всього зчитано ${names.length} ПІБ з колонки D`);
      if (names.length > 0) {
        console.log(`[Excel] Перші кілька ПІБ: ${names.slice(0, 5).map(n => n.name).join(', ')}...`);
      }

      return names;
    } catch (err) {
      throw new Error(`Помилка читання Excel: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  /**
   * Прочитати Excel файл та повернути workbook
   * @param filePath Шлях до файлу
   * @returns Workbook об'єкт
   */
  async readWorkbook(filePath: string): Promise<xlsx.WorkBook> {
    try {
      const data = await fs.readFile(filePath);
      return xlsx.read(data, { type: 'buffer' });
    } catch (err) {
      throw new Error(`Помилка читання Excel: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  /**
   * Отримати кількість листів в Excel файлі
   * @param filePath Шлях до файлу
   * @returns Кількість листів
   */
  async getSheetsCount(filePath: string): Promise<number> {
    const workbook = await this.readWorkbook(filePath);
    return workbook.SheetNames.length;
  }

  /**
   * Отримати назви листів в Excel файлі
   * @param filePath Шлях до файлу
   * @returns Масив назв листів
   */
  async getSheetNames(filePath: string): Promise<string[]> {
    const workbook = await this.readWorkbook(filePath);
    return workbook.SheetNames;
  }
}
