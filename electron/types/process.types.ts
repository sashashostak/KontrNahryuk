/**
 * Типи для результатів обробки процесів
 */

/**
 * Базовий результат обробки
 */
export interface ProcessResult<T = any> {
  /** Чи успішна обробка */
  ok: boolean;
  /** Повідомлення про помилку (якщо ok === false) */
  error?: string;
  /** Шлях до вихідного файлу */
  out?: string;
  /** Логи обробки */
  logs?: string;
  /** Додаткове повідомлення */
  message?: string;
  /** Статистика обробки */
  stats?: T;
  /** Додаткові результати */
  results?: any[];
  /** Список створених файлів */
  files?: string[];
}

/**
 * Статистика обробки Excel
 */
export interface ExcelProcessStats {
  /** Кількість оброблених файлів */
  filesProcessed?: number;
  /** Кількість записаних рядків */
  rowsWritten?: number;
  /** Кількість знайдених підрозділів */
  unitsFound?: number;
}

/**
 * Статистика обробки ЖБД
 */
export interface ZBDProcessStats {
  /** Кількість оброблених рядків */
  rowsProcessed?: number;
}

/**
 * Статистика нарізки штатки
 */
export interface ShtatSliceStats {
  /** Кількість підрозділів */
  subunitsCount?: number;
  /** Кількість створених файлів */
  filesCreated?: number;
}

/**
 * Результат нарізки штатки
 */
export interface ShtatSliceResult extends ProcessResult<ShtatSliceStats> {
  /** Папка з вихідними файлами */
  outputFolder?: string;
  /** Список створених файлів */
  files?: string[];
}

/**
 * Статистика обробки Word документів
 */
export interface WordProcessStats {
  /** Кількість токенів */
  tokens?: number;
  /** Кількість параграфів */
  paragraphs?: number;
  /** Кількість знайдених збігів */
  matched?: number;
  /** Загальна кількість створених документів */
  totalDocuments?: number;
  /** Деталі по кожному документу */
  documents?: Array<{
    type: string;
    matched: number;
  }>;
}

/**
 * Параметри для виклику Python скрипту
 */
export interface PythonProcessOptions {
  /** Шлях до вхідного файлу */
  inputPath?: string;
  /** Шлях до вихідного файлу */
  outputPath?: string;
  /** Папка з вихідними файлами */
  outputFolder?: string;
  /** Додаткові параметри */
  [key: string]: any;
}

/**
 * Результат виконання Python скрипту
 */
export interface PythonProcessResult {
  /** Чи успішне виконання */
  success: boolean;
  /** Повідомлення про помилку */
  error?: string;
  /** Шлях до вихідного файлу */
  output_path?: string;
  /** Папка з вихідними файлами */
  output_folder?: string;
  /** Кількість оброблених рядків */
  rows_processed?: number;
  /** Кількість підрозділів */
  subunits_count?: number;
  /** Кількість створених файлів */
  files_created?: number;
  /** Список файлів */
  files?: string[];
  /** Повідомлення */
  message?: string;
}
