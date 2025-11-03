/**
 * StructureAnalyzer - Клас для аналізу структури наказів та пошуку
 *
 * Відповідальність:
 * - Пошук за ключовими словами в структурі
 * - Пошук розпоряджень з ПІБ з Excel
 * - Додавання ієрархії батьківських елементів
 * - Збір статистики пошуку
 */

import { OrderItem, ExcelName } from '../../types/order.types';
import { IStructureAnalyzer } from '../../interfaces/IProcessor';
import { UkrainianNameDeclension } from '../UkrainianNameDeclension';

/**
 * Статистика пошуку
 */
export interface SearchStatistics {
  /** Загальна кількість знайдених елементів */
  total: number;
  /** Кількість пунктів */
  points: number;
  /** Кількість підпунктів */
  subpoints: number;
  /** Кількість штрихпунктів */
  dashPoints: number;
  /** Кількість параграфів */
  paragraphs: number;
}

/**
 * Клас для аналізу та пошуку в структурі наказів
 */
export class StructureAnalyzer implements IStructureAnalyzer<OrderItem[]> {
  /**
   * Аналізувати структуру наказу
   * @param structure Структура для аналізу
   * @returns Статистика структури
   */
  analyze(structure: OrderItem[]): SearchStatistics {
    return this.collectStatistics(structure);
  }

  /**
   * Знайти розпорядження з ПІБ з Excel в структурі
   * @param structure Структура наказу
   * @param excelNames Список ПІБ з Excel
   * @returns Знайдені елементи з ієрархією
   */
  findOrdersWithNames(structure: OrderItem[], excelNames: ExcelName[]): OrderItem[] {
    const results: OrderItem[] = [];
    const addedIndices = new Set<number>();

    const orderKeywordRegex = /розпоряд(женн[іїя]|ження)/i;

    // Статистика
    let foundParagraphs = 0;
    let foundPoints = 0;
    let foundSubpoints = 0;
    let foundDashPoints = 0;

    const addWithHierarchy = (item: OrderItem): void => {
      const hierarchyChain = this.getHierarchyChain(item);

      console.log(`[findOrderInStructure] Додавання ієрархії для "${item.text.substring(0, 40)}..."`);
      for (const h of hierarchyChain) {
        console.log(`[findOrderInStructure]   ${h.type}${h.number ? ` ${h.number}` : ''}: "${h.text.substring(0, 40)}..."`);
      }

      for (const hierarchyItem of hierarchyChain) {
        if (!addedIndices.has(hierarchyItem.index)) {
          results.push(hierarchyItem);
          addedIndices.add(hierarchyItem.index);

          if (hierarchyItem.type === 'dash-point') {
            foundDashPoints++;
            console.log(`[findOrderInStructure]   ✅ Додано ШтрихПункт: "${hierarchyItem.text.substring(0, 40)}..."`);
          } else if (hierarchyItem.type === 'point') {
            foundPoints++;
          } else if (hierarchyItem.type === 'subpoint') {
            foundSubpoints++;
          } else if (hierarchyItem.type === 'paragraph') {
            foundParagraphs++;
          }
        }
      }
    };

    const searchRecursive = (items: OrderItem[]): void => {
      for (const item of items) {
        // Перевірка 1: Чи є слово "розпорядженні"
        const containsOrderKeyword = orderKeywordRegex.test(item.text);

        if (containsOrderKeyword) {
          // Перевірка 2: Чи є ПІБ з Excel
          const matchedNames: Array<{name: string; sheet: string}> = [];

          for (const excelName of excelNames) {
            if (!excelName.name || excelName.name.trim() === '') continue;

            if (UkrainianNameDeclension.findNameMatch(item.text, excelName.name.trim())) {
              matchedNames.push({
                name: excelName.name.trim(),
                sheet: excelName.sheetName
              });
            }
          }

          // AND логіка: додаємо тільки якщо Є І "розпорядженні" І ПІБ
          if (matchedNames.length > 0) {
            console.log(`[findOrderInStructure] 🎯 Знайдено збіг в ${item.type}${item.number ? ` ${item.number}` : ''}`);
            matchedNames.forEach(match => {
              console.log(`[findOrderInStructure]    ПІБ: "${match.name}" з листа Excel "${match.sheet}"`);
            });
            console.log(`[findOrderInStructure]    Текст: "${item.text.substring(0, 100)}..."`);

            if (item.parent) {
              console.log(`[findOrderInStructure]    Батько: ${item.parent.type}${item.parent.number ? ` ${item.parent.number}` : ''}`);
            }

            addWithHierarchy(item);
          }
        }

        // Рекурсивний пошук в дочірніх елементах
        if (item.children.length > 0) {
          searchRecursive(item.children);
        }
      }
    };

    searchRecursive(structure);

    console.log(`[findOrderInStructure] === СТАТИСТИКА ПОШУКУ ===`);
    console.log(`[findOrderInStructure] Всього елементів в результаті: ${results.length}`);
    console.log(`[findOrderInStructure]   - Пунктів: ${foundPoints}`);
    console.log(`[findOrderInStructure]   - Підпунктів: ${foundSubpoints}`);
    console.log(`[findOrderInStructure]   - ШтрихПунктів: ${foundDashPoints} ⭐`);
    console.log(`[findOrderInStructure]   - Абзаців: ${foundParagraphs}`);

    return results.sort((a, b) => a.index - b.index);
  }

  /**
   * Знайти елементи в структурі за ключовим словом
   * @param structure Структура наказу
   * @param keyword Ключове слово для пошуку
   * @returns Знайдені елементи з ієрархією
   */
  find(structure: OrderItem[], keyword: string): OrderItem[] {
    const results: OrderItem[] = [];
    const addedIndices = new Set<number>();
    const normalizedKeyword = keyword.toLowerCase();

    // Статистика
    let foundParagraphs = 0;
    let foundPoints = 0;
    let foundSubpoints = 0;
    let foundDashPoints = 0;

    const addWithHierarchy = (item: OrderItem): void => {
      const hierarchyChain = this.getHierarchyChain(item);

      console.log(`[findInOrderStructure] Додавання ієрархії для "${item.text.substring(0, 40)}..."`);
      for (const h of hierarchyChain) {
        console.log(`[findInOrderStructure]   ${h.type}${h.number ? ` ${h.number}` : ''}: "${h.text.substring(0, 40)}..."`);
      }

      for (const hierarchyItem of hierarchyChain) {
        if (!addedIndices.has(hierarchyItem.index)) {
          results.push(hierarchyItem);
          addedIndices.add(hierarchyItem.index);

          if (hierarchyItem.type === 'dash-point') {
            foundDashPoints++;
            console.log(`[findInOrderStructure]   ✅ Додано ШтрихПункт: "${hierarchyItem.text.substring(0, 40)}..."`);
          } else if (hierarchyItem.type === 'point') {
            foundPoints++;
          } else if (hierarchyItem.type === 'subpoint') {
            foundSubpoints++;
          } else if (hierarchyItem.type === 'paragraph') {
            foundParagraphs++;
          }
        }
      }
    };

    const searchRecursive = (items: OrderItem[]): void => {
      for (const item of items) {
        const normalizedText = item.text.toLowerCase();

        if (normalizedText.includes(normalizedKeyword)) {
          console.log(`[findInOrderStructure] 🎯 Знайдено збіг в ${item.type}${item.number ? ` ${item.number}` : ''}: "${item.text.substring(0, 60)}..."`);

          if (item.parent) {
            console.log(`[findInOrderStructure]    Батько: ${item.parent.type}${item.parent.number ? ` ${item.parent.number}` : ''}: "${item.parent.text.substring(0, 40)}..."`);
          }

          addWithHierarchy(item);
        }

        // Рекурсивний пошук в дочірніх елементах
        if (item.children.length > 0) {
          searchRecursive(item.children);
        }
      }
    };

    searchRecursive(structure);

    console.log(`[findInOrderStructure] === СТАТИСТИКА ПОШУКУ ===`);
    console.log(`[findInOrderStructure] Всього елементів в результаті: ${results.length}`);
    console.log(`[findInOrderStructure]   - Пунктів: ${foundPoints}`);
    console.log(`[findInOrderStructure]   - Підпунктів: ${foundSubpoints}`);
    console.log(`[findInOrderStructure]   - ШтрихПунктів: ${foundDashPoints} ⭐`);
    console.log(`[findInOrderStructure]   - Абзаців: ${foundParagraphs}`);

    return results.sort((a, b) => a.index - b.index);
  }

  /**
   * Отримати ланцюжок ієрархії для елемента (від кореня до елемента)
   * @param item Елемент
   * @returns Ланцюжок ієрархії
   */
  private getHierarchyChain(item: OrderItem): OrderItem[] {
    const hierarchyChain: OrderItem[] = [];

    let current: OrderItem | undefined = item;
    while (current) {
      hierarchyChain.unshift(current);
      current = current.parent;
    }

    return hierarchyChain;
  }

  /**
   * Зібрати статистику по структурі
   * @param structure Структура наказу
   * @returns Статистика
   */
  private collectStatistics(structure: OrderItem[]): SearchStatistics {
    let points = 0;
    let subpoints = 0;
    let dashPoints = 0;
    let paragraphs = 0;

    const countRecursive = (items: OrderItem[]): void => {
      for (const item of items) {
        if (item.type === 'point') points++;
        else if (item.type === 'subpoint') subpoints++;
        else if (item.type === 'dash-point') dashPoints++;
        else if (item.type === 'paragraph') paragraphs++;

        if (item.children.length > 0) {
          countRecursive(item.children);
        }
      }
    };

    countRecursive(structure);

    const total = points + subpoints + dashPoints + paragraphs;

    return {
      total,
      points,
      subpoints,
      dashPoints,
      paragraphs
    };
  }
}
