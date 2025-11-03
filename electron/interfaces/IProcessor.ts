/**
 * Базовий інтерфейс для процесорів обробки
 */

import { ProcessResult } from '../types/process.types';

/**
 * Базовий інтерфейс процесора
 */
export interface IProcessor<TInput = any, TOutput = any> {
  /**
   * Обробити вхідні дані
   * @param input Вхідні дані для обробки
   * @returns Результат обробки
   */
  process(input: TInput): Promise<ProcessResult<TOutput>>;

  /**
   * Валідувати вхідні дані (опціонально)
   * @param input Вхідні дані
   * @returns true якщо дані валідні, інакше повідомлення про помилку
   */
  validate?(input: TInput): string | true;
}

/**
 * Інтерфейс для парсерів документів
 */
export interface IDocumentParser<TInput = any, TOutput = any> {
  /**
   * Розпарсити документ
   * @param input Вхідні дані (зазвичай буфер або шлях до файлу)
   * @returns Розпарсені дані
   */
  parse(input: TInput): Promise<TOutput>;
}

/**
 * Інтерфейс для аналізаторів структури
 */
export interface IStructureAnalyzer<TStructure = any> {
  /**
   * Проаналізувати структуру
   * @param structure Структура для аналізу
   * @returns Результат аналізу
   */
  analyze(structure: TStructure): any;

  /**
   * Знайти елементи в структурі за критеріями
   * @param structure Структура
   * @param criteria Критерії пошуку
   * @returns Знайдені елементи
   */
  find(structure: TStructure, criteria: any): any[];
}

/**
 * Інтерфейс для запису документів
 */
export interface IDocumentWriter<TInput = any> {
  /**
   * Створити та зберегти документ
   * @param data Дані для документу
   * @param outputPath Шлях для збереження
   * @returns Шлях до збереженого файлу
   */
  write(data: TInput, outputPath: string): Promise<string>;
}
