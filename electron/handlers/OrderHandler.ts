/**
 * OrderHandler - IPC обробник для обробки наказів
 *
 * Відповідальність:
 * - Обробка order:process запитів
 * - Автовідкриття створених документів
 */

import { IpcMain, shell } from 'electron';
import { IIPCHandler } from './IIPCHandler';
import { OrderProcessor } from '../services/order/OrderProcessor';
import { OrderProcessPayload } from '../types/order.types';

/**
 * Handler для обробки наказів
 */
export class OrderHandler implements IIPCHandler {
  private orderProcessor: OrderProcessor;

  constructor() {
    this.orderProcessor = new OrderProcessor();
  }

  /**
   * Зареєструвати IPC обробники
   */
  register(ipcMain: IpcMain): void {
    ipcMain.handle('order:process', async (e, payload: OrderProcessPayload) => {
      try {
        console.log('[OrderHandler] Processing order...');

        // Викликаємо обробку
        const result = await this.orderProcessor.process(payload);

        // Автовідкриття документів якщо потрібно
        if (result.ok && payload.flags?.autoOpen && result.results && result.results.length > 0) {
          try {
            const results = result.results;
            for (let i = 0; i < results.length; i++) {
              setTimeout(() => {
                shell.openPath(results[i].path);
                console.log(`[OrderHandler] Auto-opening document ${i + 1}/${results.length}:`, results[i].path);
              }, 500 + i * 200);
            }
          } catch (err) {
            console.error('[OrderHandler] Auto-open error:', err);
          }
        }

        return result;
      } catch (err) {
        console.error('[OrderHandler] Handler error:', err);
        return {
          ok: false,
          error: `Помилка handler: ${err instanceof Error ? err.message : String(err)}`
        };
      }
    });

    console.log('[OrderHandler] Registered handlers: order:process');
  }
}
