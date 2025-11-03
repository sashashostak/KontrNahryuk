/**
 * Скрипт для копіювання Python файлів в dist папку під час build
 */

const fs = require('fs');
const path = require('path');

const sourceDir = path.join(__dirname, '..', 'python');
const destDir = path.join(__dirname, '..', 'dist', 'python');

/**
 * Рекурсивно копіює директорію
 */
function copyDirectory(src, dest) {
  // Створюємо цільову директорію якщо не існує
  if (!fs.existsSync(dest)) {
    fs.mkdirSync(dest, { recursive: true });
  }

  // Читаємо вміст вихідної директорії
  const entries = fs.readdirSync(src, { withFileTypes: true });

  for (const entry of entries) {
    const srcPath = path.join(src, entry.name);
    const destPath = path.join(dest, entry.name);

    if (entry.isDirectory()) {
      // Рекурсивно копіюємо піддиректорії
      copyDirectory(srcPath, destPath);
    } else {
      // Копіюємо файл
      fs.copyFileSync(srcPath, destPath);
    }
  }
}

console.log('📋 Копіювання Python скриптів...');
console.log(`   Джерело: ${sourceDir}`);
console.log(`   Призначення: ${destDir}`);

try {
  copyDirectory(sourceDir, destDir);
  console.log('✅ Python скрипти успішно скопійовані!');
} catch (error) {
  console.error('❌ Помилка копіювання Python скриптів:', error);
  process.exit(1);
}
