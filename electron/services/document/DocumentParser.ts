/**
 * DocumentParser - Клас для парсингу Word документів
 *
 * Відповідальність:
 * - Витягування параграфів з Word документів
 * - Розбір структури наказів (пункти, підпункти, штрихпункти)
 * - Нормалізація тексту
 */

import * as mammoth from 'mammoth';
import { OrderItem, ExcelName } from '../../types/order.types';
import { IDocumentParser } from '../../interfaces/IProcessor';

/**
 * Результат витягування параграфів
 */
export interface ExtractedParagraphs {
  /** Параграфи з текстом та HTML */
  paragraphs: Array<{ text: string; html: string }>;
  /** Перший рядок документу */
  firstLine: string;
}

/**
 * Клас для парсингу Word документів та структури наказів
 */
export class DocumentParser implements IDocumentParser<ArrayBuffer, ExtractedParagraphs> {
  /**
   * Витягнути параграфи з Word документу
   * @param wordBuf Буфер Word документу
   * @returns Параграфи та перший рядок
   */
  async parse(wordBuf: ArrayBuffer): Promise<ExtractedParagraphs> {
    return this.extractParagraphs(wordBuf);
  }

  /**
   * Витягнути форматовані параграфи з Word документу
   * @param wordBuf Буфер Word документу
   * @returns Параграфи та перший рядок
   */
  async extractParagraphs(wordBuf: ArrayBuffer): Promise<ExtractedParagraphs> {
    try {
      const result = await mammoth.convertToHtml({
        buffer: Buffer.from(wordBuf)
      });

      const htmlParagraphs = result.value.split(/<\/?p[^>]*>/i).filter(p => p.trim().length > 0);

      const paragraphs = htmlParagraphs.map((htmlPara) => {
        const text = htmlPara.replace(/<[^>]+>/g, '').trim();
        const html = htmlPara.trim();

        return { text, html };
      }).filter(p => p.text.length > 0);

      const firstLine = paragraphs.length > 0 ? paragraphs[0].text : '';

      return { paragraphs, firstLine };
    } catch (err) {
      throw new Error(`Помилка читання Word: ${err instanceof Error ? err.message : String(err)}`);
    }
  }

  /**
   * Розпарсити структуру наказу на пункти та підпункти
   * @param paragraphs Параграфи документу
   * @returns Структура наказу
   */
  parseOrderStructure(paragraphs: Array<{ text: string; html: string }>): OrderItem[] {
    const structure: OrderItem[] = [];
    let currentPoint: OrderItem | null = null;
    let currentSubpoint: OrderItem | null = null;
    let currentDashPoint: OrderItem | null = null;

    console.log('[parseOrderStructure] Початок розбору структури...\n');

    for (let i = 0; i < paragraphs.length; i++) {
      const para = paragraphs[i];
      const text = para.text.trim();
      const html = para.html.trim();

      // Розпізнавання основних пунктів (1, 2, 3, ... або 1., 2., 3., ...)
      const pointMatch = text.match(/^(\d+)\.?\s+(.+)/) && !text.match(/^\d+\.\d+/);
      if (pointMatch) {
        const matches = text.match(/^(\d+)\.?\s+(.+)/);
        const pointNumber = matches![1];
        const pointText = matches![2];

        console.log(`[parseOrderStructure] Знайдено пункт ${pointNumber}: "${pointText.substring(0, 50)}..."`);

        currentPoint = {
          type: 'point',
          number: pointNumber,
          text: text,
          html: html,
          index: i,
          children: []
        };
        structure.push(currentPoint);
        currentSubpoint = null;
        currentDashPoint = null;
        continue;
      }

      // Розпізнавання підпунктів (7.1, 8.3, ... або 7.1., 8.3., ...)
      const subpointMatch = text.match(/^(\d+\.\d+)\.?\s+(.+)/);
      if (subpointMatch) {
        const subpointNumber = subpointMatch[1];
        const subpointText = subpointMatch[2];

        console.log(`[parseOrderStructure] Знайдено підпункт ${subpointNumber}: "${subpointText.substring(0, 50)}..."`);

        currentSubpoint = {
          type: 'subpoint',
          number: subpointNumber,
          text: text,
          html: html,
          index: i,
          children: [],
          parent: currentPoint || undefined
        };

        if (currentPoint) {
          currentPoint.children.push(currentSubpoint);
        } else {
          structure.push(currentSubpoint);
        }
        currentDashPoint = null;
        continue;
      }

      // Перевірка на штрихпункт за військовим званням
      if (this.isDashPointByPattern(text)) {
        console.log(`[parseOrderStructure] ⭐⭐⭐ ШтрихПункт (звання) на позиції ${i}: "${text}"`);

        const dashpoint: OrderItem = {
          type: 'dash-point',
          text: text,
          html: html,
          index: i,
          children: [],
          parent: currentSubpoint || currentPoint || undefined
        };

        if (currentSubpoint) {
          currentSubpoint.children.push(dashpoint);
          console.log(`[parseOrderStructure]    → Додано до підпункту ${currentSubpoint.number}`);
        } else if (currentPoint) {
          currentPoint.children.push(dashpoint);
          console.log(`[parseOrderStructure]    → Додано до пункту ${currentPoint.number}`);
        } else {
          structure.push(dashpoint);
          console.log(`[parseOrderStructure]    → УВАГА: Додано до кореня`);
        }

        currentDashPoint = dashpoint;
        continue;
      }

      // Звичайні абзаци
      const paragraph: OrderItem = {
        type: 'paragraph',
        text: text,
        html: html,
        index: i,
        children: [],
        parent: currentDashPoint || currentSubpoint || currentPoint || undefined
      };

      if (currentDashPoint) {
        currentDashPoint.children.push(paragraph);
      } else if (currentSubpoint) {
        currentSubpoint.children.push(paragraph);
      } else if (currentPoint) {
        currentPoint.children.push(paragraph);
      } else {
        structure.push(paragraph);
      }
    }

    // Діагностичний вивід структури
    this.printStructure(structure);

    return structure;
  }

  /**
   * Перевірка чи є текст штрихпунктом за патерном
   * @param text Текст для перевірки
   * @returns true якщо це штрихпункт
   */
  private isDashPointByPattern(text: string): boolean {
    const cleanText = text.trim().toLowerCase();

    // Перевірка 1: Чи є це дата
    if (this.isDatePattern(text)) {
      return true;
    }

    // Перевірка 2: Чи починається з "нижчепойменованих військовослужбовців"
    const phrase = 'нижчепойменованих військовослужбовців';
    if (cleanText.startsWith(phrase)) {
      console.log(`[isDashPoint] ✅ Знайдено фразу: "${text}"`);
      return true;
    }

    // Перевірка 3: Чи є це військове звання
    const allowedRanks = [
      'солдат',
      'старший солдат',
      'молодший сержант',
      'сержант',
      'старший сержант',
      'головний сержант',
      'штаб-сержант',
      'капітан',
      'майор',
      'молодший лейтенант',
      'лейтенант',
      'старший лейтенант'
    ];

    for (const rank of allowedRanks) {
      if (cleanText === rank ||
          cleanText === `${rank} -` ||
          cleanText === `${rank}-` ||
          cleanText === `${rank}:` ||
          cleanText === `${rank} :`) {
        console.log(`[isDashPoint] ✅ Знайдено звання: "${text}"`);
        return true;
      }
    }

    return false;
  }

  /**
   * Перевірка чи є текст датою у форматі "з DD місяць YYYY року:"
   * @param text Текст для перевірки
   * @returns true якщо це дата
   */
  private isDatePattern(text: string): boolean {
    const cleanText = text.trim().toLowerCase();

    const ukrainianMonths = [
      'січня', 'січень',
      'лютого', 'лютий',
      'березня', 'березень',
      'квітня', 'квітень',
      'травня', 'травень',
      'червня', 'червень',
      'липня', 'липень',
      'серпня', 'серпень',
      'вересня', 'вересень',
      'жовтня', 'жовтень',
      'листопада', 'листопад',
      'грудня', 'грудень'
    ];

    const monthsPattern = ukrainianMonths.join('|');
    const dateRegex = new RegExp(
      `^з\\s+(\\d{1,2})\\s+(${monthsPattern})\\s+(\\d{4})\\s+року\\s*:?\\s*$`,
      'i'
    );

    const match = cleanText.match(dateRegex);

    if (!match) {
      return false;
    }

    const day = parseInt(match[1], 10);
    if (day < 1 || day > 31) {
      return false;
    }

    const year = parseInt(match[3], 10);
    if (year < 2020 || year > 2100) {
      return false;
    }

    console.log(`[isDatePattern] ✅ Знайдено дату: "${text}"`);
    return true;
  }

  /**
   * Нормалізація тексту для порівняння
   * @param str Текст для нормалізації
   * @returns Нормалізований текст
   */
  normalizeText(str: string): string {
    return str.toLowerCase()
      .replace(/[«»"""''`]/g, '"')
      .replace(/[—–−]/g, '-')
      .replace(/…/g, '...')
      .replace(/\s+/g, ' ')
      .trim();
  }

  /**
   * Діагностичний вивід структури
   * @param structure Структура наказу
   */
  private printStructure(structure: OrderItem[]): void {
    console.log('\n[parseOrderStructure] === СТРУКТУРА ДОКУМЕНТА ===');

    const printItems = (items: OrderItem[], depth = 0): void => {
      for (const item of items) {
        const indent = '  '.repeat(depth);
        const icon = item.type === 'dash-point' ? '⭐⭐⭐' :
                     item.type === 'point' ? '📌' :
                     item.type === 'subpoint' ? '📍' : '📝';
        console.log(`${indent}${icon} ${item.type}${item.number ? ` ${item.number}` : ''}: "${item.text.substring(0, 50)}..." (idx: ${item.index})`);
        if (item.children.length > 0) {
          printItems(item.children, depth + 1);
        }
      }
    };

    printItems(structure);
    console.log('[parseOrderStructure] === КІНЕЦЬ СТРУКТУРИ ===\n');

    // Підрахунок штрихпунктів
    const countDashPoints = (items: OrderItem[]): number => {
      let count = 0;
      for (const item of items) {
        if (item.type === 'dash-point') count++;
        count += countDashPoints(item.children);
      }
      return count;
    };

    const dashPointCount = countDashPoints(structure);
    console.log(`[parseOrderStructure] ЗАГАЛОМ ШТРИХПУНКТІВ У СТРУКТУРІ: ${dashPointCount}\n`);
  }
}
