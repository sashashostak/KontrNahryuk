/**
 * Спільні типи та утиліти
 */

/**
 * Рівень логування
 */
export type LogLevel = 'info' | 'warn' | 'error' | 'debug';

/**
 * Запис логу
 */
export interface LogEntry {
  /** Рівень логу */
  level: LogLevel;
  /** Повідомлення */
  message: string;
  /** Мітка часу */
  timestamp: Date;
  /** Додаткові дані */
  meta?: any;
}

/**
 * Параметри для діалогу збереження файлу
 */
export interface SaveDialogOptions {
  /** Заголовок діалогу */
  title?: string;
  /** Шлях за замовчуванням */
  defaultPath?: string;
  /** Кнопка підтвердження */
  buttonLabel?: string;
  /** Фільтри файлів */
  filters?: FileFilter[];
}

/**
 * Параметри для діалогу відкриття файлу
 */
export interface OpenDialogOptions {
  /** Заголовок діалогу */
  title?: string;
  /** Шлях за замовчуванням */
  defaultPath?: string;
  /** Кнопка підтвердження */
  buttonLabel?: string;
  /** Фільтри файлів */
  filters?: FileFilter[];
  /** Властивості діалогу */
  properties?: Array<'openFile' | 'openDirectory' | 'multiSelections'>;
}

/**
 * Фільтр файлів для діалогів
 */
export interface FileFilter {
  /** Назва фільтру */
  name: string;
  /** Розширення файлів */
  extensions: string[];
}

/**
 * Інформація про файл
 */
export interface FileInfo {
  /** Назва файлу */
  name: string;
  /** Повний шлях */
  path: string;
  /** Розмір в байтах */
  size: number;
  /** Дата створення */
  created: Date;
  /** Дата модифікації */
  modified: Date;
  /** Чи це директорія */
  isDirectory: boolean;
  /** Розширення файлу */
  extension?: string;
}

/**
 * Конфігурація для IPC каналу
 */
export interface IPCChannelConfig {
  /** Назва каналу */
  channel: string;
  /** Опис каналу */
  description?: string;
  /** Чи потрібна валідація */
  requiresValidation?: boolean;
}

/**
 * Результат валідації
 */
export interface ValidationResult {
  /** Чи валідні дані */
  valid: boolean;
  /** Повідомлення про помилки */
  errors?: string[];
  /** Попередження */
  warnings?: string[];
}

/**
 * Опції для сервісу
 */
export interface ServiceOptions {
  /** Чи увімкнути логування */
  enableLogging?: boolean;
  /** Чи увімкнути кешування */
  enableCaching?: boolean;
  /** Таймаут операцій (мс) */
  timeout?: number;
}
