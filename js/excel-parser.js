const XLSX = require("xlsx");
const path = require("path");
const fs = require("fs").promises;

function normalizePath(filePath) {
  if (!filePath) return "";
  let cleanPath = filePath.trim();
  if (!cleanPath) return "";

  if (cleanPath.startsWith("http://") || cleanPath.startsWith("https://")) {
    return cleanPath;
  }

  // Убираем начальный слэш для относительных путей
  if (cleanPath.startsWith("/")) {
    cleanPath = cleanPath.substring(1);
  }
  
  cleanPath = cleanPath.replace(/\\/g, "/");
  return cleanPath;
}

async function findFileByType(folderPath, fileType) {
  try {
    // Убираем начальный слэш если есть
    let cleanFolder = folderPath;
    if (cleanFolder.startsWith("/")) {
      cleanFolder = cleanFolder.substring(1);
    }
    
    const fullPath = path.join(__dirname, "..", cleanFolder);

    try {
      await fs.access(fullPath);
    } catch {
      console.warn(`Папка не существует: ${fullPath}`);
      return null;
    }

    const files = await fs.readdir(fullPath);

    const foundFile = files.find((file) => {
      const ext = path.extname(file).toLowerCase();
      return ext === `.${fileType.toLowerCase()}`;
    });

    if (foundFile) {
      // Возвращаем путь без начального слэша
      const relativePath = `${cleanFolder}/${foundFile}`.replace(/\\/g, "/");
      return relativePath;
    }
    return null;
  } catch (error) {
    console.warn(
      `Не удалось прочитать папку ${folderPath} для типа ${fileType}:`,
      error.message
    );
    return null;
  }
}

function unescapeHtml(text) {
  if (!text || typeof text !== 'string') return '';

  const entities = {
    '&amp;': '&',
    '<': '<',
    '>': '>',
    '&quot;': '"',
    '&#039;': "'",
    '&apos;': "'"
  };

  return text.replace(/&amp;|<|>|&quot;|&#039;|&apos;/g, match => entities[match]);
}

function normalizeCustomer(customerName) {
  if (!customerName) return "";
  const decoded = unescapeHtml(customerName);
  return decoded.trim();
}

function normalizeEquipment(equipmentName) {
  if (!equipmentName || equipmentName === "-" || equipmentName.trim() === "") {
    return "Не указано";
  }
  const decoded = unescapeHtml(equipmentName);
  return decoded.trim();
}

function normalizeMaterial(materialName) {
  if (!materialName || materialName === "-" || materialName.trim() === "") {
    return "Не указан";
  }
  return materialName.trim();
}

async function parseExcelFile(filePath) {
  try {
    console.log(`Попытка чтения файла: ${filePath}`);

    const fsSync = require("fs");
    if (!fsSync.existsSync(filePath)) {
      throw new Error(`Excel файл не найден: ${filePath}`);
    }

    const workbook = XLSX.readFile(filePath);
    console.log("Файл прочитан. Листы:", workbook.SheetNames);

    if (workbook.SheetNames.length === 0) {
      throw new Error("Excel файл не содержит листов");
    }

    const firstSheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[firstSheetName];

    const jsonData = XLSX.utils.sheet_to_json(worksheet, {
      defval: "",
      raw: false,
      dateNF: "yyyy-mm-dd",
    });

    console.log(
      `Преобразовано ${jsonData.length} строк из листа '${firstSheetName}'`
    );

    if (jsonData.length === 0) {
      console.warn("Excel файл пуст или не содержит данных.");
      return {};
    }

    const structuredData = {};
    const validationErrors = [];

    for (const [index, item] of jsonData.entries()) {
      const validationError = validateRow(item, index);
      if (validationError) {
        validationErrors.push(validationError);
        continue;
      }

      const categoryName = String(item["Категория"] || "Без категории").trim();
      const typeSize = String(item["Типоразмер"] || "").trim();
      const subcategoryName = "Все товары";

      if (!structuredData[categoryName]) {
        structuredData[categoryName] = {};
      }

      if (!structuredData[categoryName][subcategoryName]) {
        structuredData[categoryName][subcategoryName] = [];
      }

      const filesPath = normalizePath(item["Путь к файлам"] || "");

      let image = "";
      let drawing = "";
      let model3d = "";

      if (filesPath) {
        const imageExtensions = ["png", "jpg", "jpeg", "gif", "bmp", "webp"];
        for (const ext of imageExtensions) {
          image = await findFileByType(filesPath, ext);
          if (image) break;
        }

        const drawingExtensions = ["pdf", "dwg", "dxf"];
        for (const ext of drawingExtensions) {
          drawing = await findFileByType(filesPath, ext);
          if (drawing) break;
        }

        const modelExtensions = ["stl", "step", "stp", "igs", "iges"];
        for (const ext of modelExtensions) {
          model3d = await findFileByType(filesPath, ext);
          if (model3d) break;
        }
      }

      const material = normalizeMaterial(item["Материал"]);
      const equipment = normalizeEquipment(item["Оборудование"]);
      const customers = normalizeCustomer(item["Заказчики"]);
      const cellSlot = String(item["Ячейка/щель"] || "").trim();

      const product = {
        id: generateProductId(categoryName, subcategoryName, index),
        number: String(item["№"] || "").trim(),
        drawingNumber: String(item["Номер чертежа"] || "").trim(),
        name: String(item["Наименование"] || "").trim(),
        category: categoryName,
        typeSize: typeSize,
        cellSlot: cellSlot,
        material: material,
        equipment: equipment,
        customers: customers,
        description: String(item["Описание"] || "").trim(),
        image: image,
        drawing: drawing,
        model3d: model3d,
        filesPath: filesPath,
      };

      structuredData[categoryName][subcategoryName].push(product);
    }

    if (validationErrors.length > 0) {
      console.warn(
        `Найдено ${validationErrors.length} ошибок валидации:`,
        validationErrors
      );
    }

    console.log("Данные успешно структурированы.");
    return structuredData;
  } catch (error) {
    console.error("Критическая ошибка при парсинге Excel файла:", error);
    throw new Error(`Ошибка парсинга Excel: ${error.message}`);
  }
}

function validateRow(item, rowIndex) {
  if (!item["Наименование"] || !String(item["Наименование"]).trim()) {
    return `Строка ${rowIndex + 2}: Отсутствует наименование`;
  }

  if (!item["Категория"] || !String(item["Категория"]).trim()) {
    return `Строка ${rowIndex + 2}: Отсутствует категория`;
  }

  if (!item["Путь к файлам"] || !String(item["Путь к файлам"]).trim()) {
    return `Строка ${rowIndex + 2}: Отсутствует путь к файлам`;
  }

  return null;
}

function generateProductId(category, subcategory, index) {
  return `${category.replace(/\s+/g, "_")}-${subcategory.replace(
    /\s+/g,
    "_"
  )}-${index}`;
}

module.exports = { parseExcelFile };