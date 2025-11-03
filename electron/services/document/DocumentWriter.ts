/**
 * DocumentWriter - Клас для створення Word документів
 *
 * Відповідальність:
 * - Створення Word документів з структурованими результатами
 * - Форматування тексту (жирний, підкреслений, курсив)
 * - Збереження документів на диск
 */

import { Document, Paragraph, Packer, TextRun, AlignmentType } from 'docx';
import * as fs from 'node:fs/promises';
import * as path from 'node:path';
import { OrderItem } from '../../types/order.types';
import { IDocumentWriter } from '../../interfaces/IProcessor';

/**
 * Клас для створення Word документів з результатами пошуку
 */
export class DocumentWriter implements IDocumentWriter<OrderItem[]> {
  /**
   * Створити та зберегти Word документ з результатами
   * @param matchedItems Знайдені елементи структури
   * @param outputPath Шлях для збереження
   * @param firstLine Перший рядок документу (необов'язково)
   * @returns Шлях до збереженого файлу
   */
  async write(matchedItems: OrderItem[], outputPath: string, firstLine?: string): Promise<string> {
    return this.createStructuredDocument(matchedItems, outputPath, firstLine);
  }

  /**
   * Створити структурований Word документ з результатами
   * @param matchedItems Знайдені елементи
   * @param outputPath Шлях збереження
   * @param firstLine Перший рядок (необов'язково)
   * @returns Шлях до файлу
   */
  async createStructuredDocument(
    matchedItems: OrderItem[],
    outputPath: string,
    firstLine?: string
  ): Promise<string> {
    const children: Paragraph[] = [];

    // Додати першу строку наказу, якщо є
    if (firstLine) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: firstLine,
              font: 'Calibri',
              size: 28 // 14pt
            })
          ],
          alignment: AlignmentType.JUSTIFIED,
          indent: {
            firstLine: 720 // Абзацний відступ (0.5 дюйма)
          },
          spacing: { after: 200 }
        })
      );
    }

    // Додати знайдені елементи або повідомлення про відсутність результатів
    if (matchedItems.length > 0) {
      for (let i = 0; i < matchedItems.length; i++) {
        const item = matchedItems[i];
        const nextItem = i < matchedItems.length - 1 ? matchedItems[i + 1] : null;

        // Додати пустий рядок перед пунктами та підпунктами
        if (item.type === 'point' || item.type === 'subpoint') {
          children.push(this.createEmptyLine());
        }

        // Додати порожній рядок перед штрихпунктом
        if (item.type === 'dash-point') {
          children.push(this.createEmptyLine());
          console.log(`[DocumentWriter] Додано порожній рядок ПЕРЕД: "${item.text}"`);
        }

        // Додати основний абзац
        children.push(this.createParagraphFromItem(item));

        // Додати порожній рядок після штрихпункту
        if (item.type === 'dash-point') {
          children.push(this.createEmptyLine());
          console.log(`[DocumentWriter] Додано порожній рядок ПІСЛЯ: "${item.text}"`);
        }

        // Додати пустий рядок після пунктів та підпунктів
        // НЕ додавати, якщо наступний елемент - підпункт або штрихпункт цього пункту
        if (item.type === 'point' || item.type === 'subpoint') {
          const shouldAddEmptyLine = !(
            item.type === 'point' &&
            nextItem &&
            (nextItem.type === 'subpoint' || nextItem.type === 'dash-point') &&
            nextItem.parent === item
          );

          if (shouldAddEmptyLine) {
            children.push(this.createEmptyLine());
          }
        }
      }
    } else {
      // Повідомлення про відсутність результатів
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: '— Нічого не знайдено за вказаними ключовими словами —',
              font: 'Calibri',
              size: 28,
              italics: true
            })
          ],
          alignment: AlignmentType.JUSTIFIED,
          indent: {
            firstLine: 720
          }
        })
      );
    }

    // Створити документ
    const doc = new Document({
      styles: {
        default: {
          document: {
            run: {
              font: 'Calibri',
              size: 28 // 14pt
            }
          }
        }
      },
      sections: [
        {
          properties: {},
          children: children
        }
      ]
    });

    // Зберегти документ
    const buffer = await Packer.toBuffer(doc);

    // Створити директорію якщо потрібно
    const dir = path.dirname(outputPath);
    await fs.mkdir(dir, { recursive: true });

    await fs.writeFile(outputPath, buffer);

    console.log(`[DocumentWriter] Документ збережено: ${outputPath}`);
    return outputPath;
  }

  /**
   * Створити параграф з елемента структури
   * @param item Елемент структури
   * @returns Параграф для Word документу
   */
  private createParagraphFromItem(item: OrderItem): Paragraph {
    // Формування тексту з номером пункту/підпункту
    let displayText = item.text;

    if (item.number && (item.type === 'point' || item.type === 'subpoint')) {
      // Видалити старий номер та додати новий
      const cleanText = item.text.replace(/^\d+(\.\d+)?\.?\s*/, '');
      displayText = `${item.number}. ${cleanText}`;
    }

    // Визначити форматування залежно від типу
    const isBold = item.type === 'point' || item.type === 'subpoint' || item.type === 'dash-point';

    // Перевірка: чи це фраза "нижчепойменованих військовослужбовців"
    const isPhraseStart = item.text.trim().toLowerCase().startsWith('нижчепойменованих військовослужбовців');

    // Підкреслювати тільки якщо це штрихпункт І це НЕ фраза
    const isUnderline = item.type === 'dash-point' && !isPhraseStart;

    // TextRun з правильним форматуванням
    const textRun = new TextRun({
      text: displayText,
      font: 'Calibri',
      size: 28, // 14pt = 28 half-points
      bold: isBold,
      underline: isUnderline ? { type: 'single' } : undefined
    });

    return new Paragraph({
      children: [textRun],
      alignment: AlignmentType.JUSTIFIED,
      indent: {
        firstLine: 720 // Абзацний відступ (0.5 дюйма)
      }
    });
  }

  /**
   * Створити порожній рядок
   * @returns Порожній параграф
   */
  private createEmptyLine(): Paragraph {
    return new Paragraph({
      children: [
        new TextRun({
          text: '',
          font: 'Calibri',
          size: 28
        })
      ],
      alignment: AlignmentType.JUSTIFIED,
      spacing: {
        before: 0,
        after: 0
      }
    });
  }
}
