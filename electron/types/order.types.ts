/**
 * Типи для роботи з наказами та структурою документів
 */

/**
 * Тип елементу структури наказу
 */
export type OrderItemType = 'point' | 'subpoint' | 'dash-point' | 'paragraph';

/**
 * Елемент структури наказу (пункт, підпункт, штрихпункт)
 */
export interface OrderItem {
  /** Тип елементу */
  type: OrderItemType;
  /** Номер пункту/підпункту (наприклад, "1", "7.1", "8.3") */
  number?: string;
  /** Текстовий вміст */
  text: string;
  /** HTML вміст */
  html: string;
  /** Оригінальний індекс в документі */
  index: number;
  /** Дочірні елементи (підпункти, штрихпункти) */
  children: OrderItem[];
  /** Батьківський елемент */
  parent?: OrderItem;
  /** ПІБ, знайдені в цьому елементі */
  matchedNames?: string[];
}

/**
 * Запис з Excel файлу (ПІБ з листа)
 */
export interface ExcelName {
  /** ПІБ */
  name: string;
  /** Назва листа Excel */
  sheetName: string;
  /** Номер листа (для сортування) */
  sheetIndex: number;
}

/**
 * Параметри для обробки наказу
 */
export interface OrderProcessPayload {
  /** Буфер Word документу */
  wordBuf: ArrayBuffer;
  /** Шлях для збереження результату */
  outputPath: string;
  /** Текст для пошуку */
  searchText?: string;
  /** Шлях до Excel файлу з ПІБ */
  excelPath?: string;
  /** Кількість листів для обробки */
  sheetsCount?: number;
  /** Прапорці режимів обробки */
  flags: {
    /** Режим розпоряджень */
    isOrder: boolean;
    /** Автовідкриття створених файлів */
    autoOpen?: boolean;
  };
  /** Режим роботи */
  mode?: 'default' | 'search' | 'order';
}

/**
 * Результат обробки одного документу
 */
export interface DocumentResult {
  /** Тип документу */
  type: string;
  /** Шлях до створеного файлу */
  path: string;
  /** Статистика обробки */
  stats: {
    /** Кількість знайдених збігів */
    matched: number;
    /** Загальна кількість елементів */
    total?: number;
  };
}
