/**
 * OrderProcessor - Головний клас для обробки наказів та розпоряджень
 *
 * Відповідальність:
 * - Координація роботи DocumentParser, StructureAnalyzer, ExcelReader, DocumentWriter
 * - Обробка пошуку тексту в наказах
 * - Обробка розпоряджень з Excel ПІБ
 * - Валідація вхідних даних
 * - Повернення результатів обробки
 */

import { OrderProcessPayload, DocumentResult } from '../../types/order.types';
import { ProcessResult, WordProcessStats } from '../../types/process.types';
import { IProcessor } from '../../interfaces/IProcessor';
import { DocumentParser } from '../document/DocumentParser';
import { StructureAnalyzer } from '../document/StructureAnalyzer';
import { ExcelReader } from '../document/ExcelReader';
import { DocumentWriter } from '../document/DocumentWriter';

/**
 * Клас для обробки наказів та створення результуючих документів
 */
export class OrderProcessor implements IProcessor<OrderProcessPayload, WordProcessStats> {
  private documentParser: DocumentParser;
  private structureAnalyzer: StructureAnalyzer;
  private excelReader: ExcelReader;
  private documentWriter: DocumentWriter;

  constructor() {
    this.documentParser = new DocumentParser();
    this.structureAnalyzer = new StructureAnalyzer();
    this.excelReader = new ExcelReader();
    this.documentWriter = new DocumentWriter();
  }

  /**
   * Обробити наказ згідно з payload
   * @param payload Параметри обробки
   * @returns Результат обробки
   */
  async process(payload: OrderProcessPayload): Promise<ProcessResult<WordProcessStats>> {
    try {
      console.log('\n\n🚨 [OrderProcessor] ПОЧАТОК ОБРОБКИ 🚨\n');
      console.log('═'.repeat(80));
      console.log('🎯 [OrderProcessor] Версія класу - ООП Рефакторинг');
      console.log('═'.repeat(80));
      console.log('\n');

      console.log('📦 [OrderProcessor] Payload:', {
        hasWordBuf: !!payload.wordBuf,
        outputPath: payload.outputPath,
        flags: payload.flags,
        mode: payload.mode || 'default',
        hasExcelPath: !!payload.excelPath,
        searchText: payload.searchText
      });

      // 1. Валідація
      const validationError = this.validate(payload);
      if (validationError !== true) {
        return { ok: false, error: validationError };
      }

      // 2. Витягнути параграфи з Word
      console.log('[OrderProcessor] Витягування параграфів з Word...');
      const { paragraphs, firstLine } = await this.documentParser.extractParagraphs(payload.wordBuf);
      console.log(`[OrderProcessor] Витягнуто ${paragraphs.length} параграфів`);

      // 3. Розбір структури наказу
      console.log('[OrderProcessor] Розбір структури наказу...');
      const orderStructure = this.documentParser.parseOrderStructure(paragraphs);
      console.log(`[OrderProcessor] Структура розбита на ${orderStructure.length} елементів верхнього рівня`);

      // 4. Обробка в залежності від режиму
      const results: DocumentResult[] = [];

      // Режим пошуку тексту
      if (payload.searchText && payload.searchText.trim()) {
        console.log(`[OrderProcessor] Режим пошуку тексту: "${payload.searchText}"`);
        const searchResult = await this.processSearchText(
          orderStructure,
          payload.searchText,
          payload.outputPath,
          firstLine
        );
        results.push(searchResult);
      }

      // Режим розпорядження
      if (payload.flags.isOrder) {
        console.log('[OrderProcessor] Режим розпорядження');

        if (!payload.excelPath) {
          return { ok: false, error: 'Для режиму Розпорядження потрібен Excel файл з ПІБ' };
        }

        const orderResult = await this.processRozporadjennya(
          orderStructure,
          payload.excelPath,
          payload.sheetsCount || 1,
          payload.outputPath,
          firstLine
        );
        results.push(orderResult);
      }

      // Перевірка що хоч щось оброблено
      if (results.length === 0) {
        return { ok: false, error: 'Введіть текст для пошуку або оберіть режим Розпорядження' };
      }

      // 5. Підсумок
      console.log(`[OrderProcessor] === ПІДСУМОК ===`);
      console.log(`[OrderProcessor] Створено документів: ${results.length}`);
      results.forEach((result, index) => {
        console.log(`[OrderProcessor] ${index + 1}. ${result.type}: ${result.path} (${result.stats.matched} збігів)`);
      });

      return {
        ok: true,
        out: results.map(r => r.path).join(', '),
        stats: {
          totalDocuments: results.length,
          documents: results.map(r => ({ type: r.type, matched: r.stats.matched }))
        },
        results: results
      };
    } catch (err) {
      console.error('[OrderProcessor] Помилка:', err);
      return {
        ok: false,
        error: `Несподівана помилка: ${err instanceof Error ? err.message : String(err)}`
      };
    }
  }

  /**
   * Валідувати вхідні дані
   * @param payload Параметри
   * @returns true або повідомлення про помилку
   */
  validate(payload: OrderProcessPayload): string | true {
    if (!payload.wordBuf) {
      return 'Word-шаблон відсутній';
    }

    if (!payload.outputPath) {
      return 'Шлях збереження відсутній';
    }

    return true;
  }

  /**
   * Обробити пошук тексту в наказі
   * @param orderStructure Структура наказу
   * @param searchText Текст для пошуку
   * @param outputPath Базовий шлях для збереження
   * @param firstLine Перший рядок документу
   * @returns Результат обробки
   */
  private async processSearchText(
    orderStructure: any[],
    searchText: string,
    outputPath: string,
    firstLine: string
  ): Promise<DocumentResult> {
    console.log(`[OrderProcessor] Пошук тексту: "${searchText}"`);

    const matchedItems = this.structureAnalyzer.find(orderStructure, searchText);
    console.log(`[OrderProcessor] Знайдено елементів: ${matchedItems.length}`);

    const searchPath = outputPath.replace('.docx', '_Пошук.docx');
    await this.documentWriter.createStructuredDocument(matchedItems, searchPath, firstLine);

    return {
      type: 'Пошук тексту',
      path: searchPath,
      stats: {
        matched: matchedItems.length,
        total: orderStructure.length
      }
    };
  }

  /**
   * Обробити розпорядження з Excel ПІБ
   * @param orderStructure Структура наказу
   * @param excelPath Шлях до Excel файлу
   * @param sheetsCount Кількість листів для обробки
   * @param outputPath Базовий шлях для збереження
   * @param firstLine Перший рядок документу
   * @returns Результат обробки
   */
  private async processRozporadjennya(
    orderStructure: any[],
    excelPath: string,
    sheetsCount: number,
    outputPath: string,
    firstLine: string
  ): Promise<DocumentResult> {
    console.log('[OrderProcessor] Обробка розпорядження...');
    console.log(`[OrderProcessor] Excel файл: ${excelPath}`);
    console.log(`[OrderProcessor] Кількість листів: ${sheetsCount}`);

    // Читання Excel
    const excelNames = await this.excelReader.readNamesFromColumnD(excelPath, sheetsCount);
    console.log(`[OrderProcessor] Знайдено ${excelNames.length} ПІБ в Excel`);

    // Пошук в структурі
    const matchedItems = this.structureAnalyzer.findOrdersWithNames(orderStructure, excelNames);
    console.log(`[OrderProcessor] Знайдено елементів структури: ${matchedItems.length}`);

    // Показати перші кілька знайдених збігів
    if (matchedItems.length > 0) {
      console.log('[OrderProcessor] Перші 3 збіги:');
      for (let i = 0; i < Math.min(3, matchedItems.length); i++) {
        const item = matchedItems[i];
        console.log(`[OrderProcessor]   ${i + 1}. ${item.type}${item.number ? ` ${item.number}` : ''}: "${item.text.substring(0, 60)}..."`);
      }
    }

    // Створення документу
    const orderPath = outputPath.replace('.docx', '_Розпорядження.docx');
    await this.documentWriter.createStructuredDocument(matchedItems, orderPath, firstLine);

    return {
      type: 'Розпорядження',
      path: orderPath,
      stats: {
        matched: matchedItems.length,
        total: orderStructure.length
      }
    };
  }
}
