/**
 * StorageService - Сервіс для роботи з локальним сховищем
 *
 * Відповідальність:
 * - Зберігання та отримання налаштувань
 * - Робота з нотатками
 * - Ініціалізація та збереження даних в JSON файл
 */

import { app } from 'electron';
import path from 'node:path';
import fs from 'node:fs/promises';

type DBData = {
  settings: { [k: string]: any };
  notes: { id: string; text: string; createdAt: number }[];
};

export interface IStorageService {
  getSetting<T = any>(key: string, fallback?: T): Promise<T>;
  setSetting<T = any>(key: string, value: T): Promise<void>;
  deleteSetting(key: string): Promise<void>;
  addNote(text: string): Promise<{ id: string; text: string; createdAt: number }>;
  listNotes(): Promise<{ id: string; text: string; createdAt: number }[]>;
}

/**
 * Singleton клас для роботи з локальним сховищем
 */
export class StorageService implements IStorageService {
  private static instance: StorageService;
  private filePath: string;
  private data: DBData = { settings: {}, notes: [] };
  private isInitialized: boolean = false;

  private constructor(filePath: string) {
    this.filePath = filePath;
    this.init().catch(console.error);
  }

  /**
   * Отримати єдиний екземпляр сервісу
   */
  static getInstance(): StorageService {
    if (!StorageService.instance) {
      const dataDir = app.getPath('userData');
      const jsonPath = path.join(dataDir, 'db.json');
      StorageService.instance = new StorageService(jsonPath);
    }
    return StorageService.instance;
  }

  /**
   * Ініціалізувати сховище (прочитати з файлу)
   */
  private async init() {
    try {
      const content = await fs.readFile(this.filePath, 'utf-8');
      this.data = JSON.parse(content);
      console.log('[StorageService] Дані завантажено з', this.filePath);
    } catch (error) {
      // Файл не існує або пошкоджений - створюємо новий
      console.log('[StorageService] Створюємо нове сховище:', this.filePath);
      this.data = { settings: {}, notes: [] };
      await this.save();
    }
    this.isInitialized = true;
  }

  /**
   * Зберегти дані в файл
   */
  private async save() {
    await fs.writeFile(this.filePath, JSON.stringify(this.data, null, 2), 'utf-8');
  }

  /**
   * Отримати налаштування
   * @param key Ключ налаштування
   * @param fallback Значення за замовчуванням
   */
  async getSetting<T>(key: string, fallback?: T): Promise<T> {
    // Чекаємо поки завершиться ініціалізація
    while (!this.isInitialized) {
      await new Promise((resolve) => setTimeout(resolve, 10));
    }

    const value = (this.data.settings[key] as T) ?? (fallback as T);
    return value;
  }

  /**
   * Встановити налаштування
   * @param key Ключ налаштування
   * @param value Значення
   */
  async setSetting<T>(key: string, value: T): Promise<void> {
    // Чекаємо поки завершиться ініціалізація
    while (!this.isInitialized) {
      await new Promise((resolve) => setTimeout(resolve, 10));
    }

    this.data.settings[key] = value;
    await this.save();
  }

  /**
   * Видалити налаштування
   * @param key Ключ налаштування
   */
  async deleteSetting(key: string): Promise<void> {
    delete this.data.settings[key];
    await this.save();
  }

  /**
   * Додати нотатку
   * @param text Текст нотатки
   */
  async addNote(text: string): Promise<{ id: string; text: string; createdAt: number }> {
    const note = {
      id: Math.random().toString(36).slice(2, 9),
      text,
      createdAt: Date.now()
    };
    this.data.notes.push(note);
    await this.save();
    return note;
  }

  /**
   * Отримати список нотаток
   */
  async listNotes(): Promise<{ id: string; text: string; createdAt: number }[]> {
    return this.data.notes;
  }
}
