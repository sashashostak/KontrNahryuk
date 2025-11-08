/**
 * PythonProcessManager - Клас для управління Python процесами
 *
 * Відповідальність:
 * - Запуск Python скриптів з різними параметрами
 * - Обробка stdout/stderr
 * - Парсинг результатів (text, JSON, __RESULT__ формат)
 * - Обробка помилок
 */

import { spawn, ChildProcess } from 'child_process';
import * as path from 'node:path';
import * as fs from 'node:fs/promises';
import {
  ProcessResult,
  PythonProcessOptions,
  PythonProcessResult,
  ExcelProcessStats,
  ZBDProcessStats,
  ShtatSliceStats
} from '../../types/process.types';

/**
 * Параметри запуску Python скрипту
 */
export interface PythonExecutionOptions {
  /** Назва скрипту (наприклад, 'process_zbd.py') */
  scriptName: string;
  /** Аргументи командного рядка */
  args?: string[];
  /** Конфігурація для передачі через stdin (JSON) */
  stdinConfig?: any;
  /** Змінні оточення */
  env?: Record<string, string>;
  /** Таймаут виконання (мс), за замовчуванням необмежений */
  timeout?: number;
}

/**
 * Клас для управління Python процесами
 */
export class PythonProcessManager {
  private pythonPath: string;

  constructor(pythonPath?: string) {
    // За замовчуванням шлях до папки python відносно dist/electron
    this.pythonPath = pythonPath || path.join(__dirname, '..', '..', '..', 'python');
  }

  /**
   * Виконати Python скрипт
   * @param options Параметри виконання
   * @returns Результат виконання
   */
  async execute(options: PythonExecutionOptions): Promise<ProcessResult> {
    try {
      const scriptPath = path.join(this.pythonPath, options.scriptName);

      // Перевірка існування скрипту
      try {
        await fs.access(scriptPath);
      } catch {
        throw new Error(`Python скрипт не знайдено: ${scriptPath}`);
      }

      // Формуємо аргументи
      const args = [scriptPath, ...(options.args || [])];

      // Формуємо змінні оточення
      const env = {
        ...process.env,
        PYTHONIOENCODING: 'utf-8',
        ...(options.env || {})
      };

      console.log(`[PythonProcessManager] Запуск: python ${args.join(' ')}`);

      // Запускаємо процес
      const python = spawn('python', args, {
        cwd: this.pythonPath,
        env: env
      });

      let stdout = '';
      let stderr = '';

      // Якщо є конфігурація для stdin - відправляємо її
      if (options.stdinConfig) {
        python.stdin.write(JSON.stringify(options.stdinConfig));
        python.stdin.end();
      }

      // Обробка stdout
      python.stdout?.on('data', (data: Buffer) => {
        const text = data.toString('utf8');
        stdout += text;
        console.log(text.trim());
      });

      // Обробка stderr
      python.stderr?.on('data', (data: Buffer) => {
        const text = data.toString('utf8');
        stderr += text;
        console.error(text.trim());
      });

      // Очікування завершення
      const result = await this.waitForProcess(python, stdout, stderr, options.timeout);

      return result;
    } catch (error: any) {
      console.error('[PythonProcessManager] Помилка:', error);
      return {
        ok: false,
        error: error.message || String(error)
      };
    }
  }

  /**
   * Очікувати завершення процесу
   * @param python Python процес
   * @param stdout Накопичений stdout
   * @param stderr Накопичений stderr
   * @param timeout Таймаут (мс)
   * @returns Результат виконання
   */
  private waitForProcess(
    python: ChildProcess,
    stdout: string,
    stderr: string,
    timeout?: number
  ): Promise<ProcessResult> {
    return new Promise((resolve) => {
      let timeoutId: NodeJS.Timeout | null = null;

      // Налаштування таймауту якщо вказано
      if (timeout) {
        timeoutId = setTimeout(() => {
          python.kill();
          resolve({
            ok: false,
            error: `Python процес перевищив таймаут ${timeout}ms`,
            logs: stdout
          });
        }, timeout);
      }

      python.on('close', (code: number | null) => {
        if (timeoutId) clearTimeout(timeoutId);

        if (code === 0) {
          console.log('[PythonProcessManager] ✅ Процес завершено успішно');

          // Спробувати розпарсити результат
          const result = this.parseResult(stdout, stderr);
          resolve(result);
        } else {
          console.error(`[PythonProcessManager] ❌ Процес завершився з кодом ${code}`);
          resolve({
            ok: false,
            error: stderr || `Python процес завершився з кодом ${code}`,
            logs: stdout.trim()
          });
        }
      });

      python.on('error', (error) => {
        if (timeoutId) clearTimeout(timeoutId);
        console.error('[PythonProcessManager] ❌ Помилка процесу:', error);
        resolve({
          ok: false,
          error: `Помилка запуску Python: ${error.message}`,
          logs: stdout
        });
      });
    });
  }

  /**
   * Розпарсити результат з stdout
   * @param stdout Вивід stdout
   * @param stderr Вивід stderr
   * @returns Результат обробки
   */
  private parseResult(stdout: string, stderr: string): ProcessResult {
    // Спроба 1: Розпарсити __RESULT__...\_\_END\_\_ формат
    const resultMatch = stdout.match(/__RESULT__(.+?)__END__/s);
    if (resultMatch) {
      try {
        const pythonResult: PythonProcessResult = JSON.parse(resultMatch[1]);

        if (pythonResult.success) {
          return {
            ok: true,
            out: pythonResult.output_path || pythonResult.output_folder,
            message: pythonResult.message,
            logs: stdout.trim(),
            stats: this.extractStats(pythonResult),
            files: pythonResult.files  // Додаємо files в корінь результату
          };
        } else {
          return {
            ok: false,
            error: pythonResult.error || 'Невідома помилка',
            logs: stdout.trim()
          };
        }
      } catch (parseError) {
        console.error('[PythonProcessManager] Помилка парсингу JSON результату:', parseError);
        // Продовжуємо з альтернативними методами
      }
    }

    // Спроба 2: Розпарсити статистику з тексту
    const stats = this.extractStatsFromText(stdout);

    // Повертаємо успішний результат з текстовою статистикою
    return {
      ok: true,
      logs: stdout.trim(),
      stats: stats
    };
  }

  /**
   * Витягнути статистику з Python результату
   * @param pythonResult Результат з Python
   * @returns Статистика
   */
  private extractStats(pythonResult: PythonProcessResult): any {
    return {
      rowsProcessed: pythonResult.rows_processed,
      subunitsCount: pythonResult.subunits_count,
      filesCreated: pythonResult.files_created
      // files видалено звідси - вони додаються окремо в корінь результату
    };
  }

  /**
   * Витягнути статистику з тексту stdout
   * @param stdout Текст виводу
   * @returns Статистика
   */
  private extractStatsFromText(stdout: string): any {
    const stats: any = {};

    const filesMatch = stdout.match(/Знайдено файлів:\s*(\d+)/);
    const writtenMatch = stdout.match(/Записано рядків:\s*(\d+)/);
    const unitsMatch = stdout.match(/Підрозділів знайдено:\s*(\d+)/);

    if (filesMatch) stats.filesProcessed = parseInt(filesMatch[1]);
    if (writtenMatch) stats.rowsWritten = parseInt(writtenMatch[1]);
    if (unitsMatch) stats.unitsFound = parseInt(unitsMatch[1]);

    return Object.keys(stats).length > 0 ? stats : undefined;
  }

  /**
   * Виконати обробку Додатку 10
   * @param options Параметри обробки
   * @returns Результат
   */
  async executeDodatok10(options: PythonProcessOptions): Promise<ProcessResult<ExcelProcessStats>> {
    const args = [
      '--input-folder', options.inputFolder!,
      '--destination-file', options.destinationFile!
    ];

    if (options.autoOpen) {
      args.push('--auto-open');
    }

    if (!options.ignoreFormulaCols) {
      args.push('--no-formula-cols');
    }

    const env: Record<string, string> = {};
    if (options.fnpCheck) env.PY_FNP_CHECK = '1';
    if (options.duplicatesCheck) env.PY_DUPLICATES_CHECK = '1';
    if (options.stroiovkaCheck) {
      env.PY_STROIOVKA_CHECK = '1';
      if (options.stroiovkaFile) env.PY_STROIOVKA_FILE = options.stroiovkaFile;
    }
    if (options.fixRank) env.PY_FIX_RANK = '1';
    if (options.fixPosition) env.PY_FIX_POSITION = '1';
    if (options.updateStatus) env.PY_UPDATE_STATUS = '1';
    if (options.correctionsFile) env.PY_CORRECTIONS_FILE = options.correctionsFile;

    const result = await this.execute({
      scriptName: 'process_dodatok10.py',
      args: args,
      env: env
    });

    return {
      ...result,
      out: options.destinationFile
    };
  }

  /**
   * Виконати обробку ЖБД
   * @param options Параметри обробки
   * @returns Результат
   */
  async executeZBD(options: PythonProcessOptions): Promise<ProcessResult<ZBDProcessStats>> {
    const config = {
      csv_path: options.csvPath,
      output_path: options.outputPath,
      config_excel_path: options.configExcelPath || null
    };

    return await this.execute({
      scriptName: 'process_zbd.py',
      stdinConfig: config
    });
  }

  /**
   * Виконати перевірку ЖБД
   * @param options Параметри перевірки
   * @returns Результат
   */
  async executeZBDCheck(options: PythonProcessOptions): Promise<ProcessResult> {
    const config = {
      word_files: options.wordFilePaths || options.wordFiles,
      excel_file: options.inputFilePath || options.excelFile,
      config_excel: options.configExcelPath || null,
      output_file: options.outputFilePath || options.outputPath
    };

    const result = await this.execute({
      scriptName: 'check_zbd.py',
      stdinConfig: config
    });

    // Автовідкриття якщо потрібно
    if (result.ok && options.autoOpen && options.outputFilePath) {
      const { shell } = require('electron');
      shell.openPath(options.outputFilePath);
    }

    // Перетворення формату результату (success замість ok для зворотної сумісності)
    return {
      success: result.ok,
      ok: result.ok,
      error: result.error,
      logs: result.logs,
      stats: result.stats || { errors: 0, warnings: 0 }
    } as any;
  }

  /**
   * Виконати нарізку штатки
   * @param options Параметри нарізки
   * @returns Результат
   */
  async executeShtatSlice(options: PythonProcessOptions): Promise<ProcessResult<ShtatSliceStats>> {
    const config = {
      input_file: options.inputFile,
      output_folder: options.outputFolder
    };

    const result = await this.execute({
      scriptName: 'shtat_slice.py',
      stdinConfig: config
    });

    // Додаємо outputFolder до результату для зручності
    if (result.ok && !result.out) {
      result.out = options.outputFolder;
    }

    return result;
  }
}
