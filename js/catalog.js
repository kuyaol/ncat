class ProductCatalog {
  constructor() {
    this.categories = {};
    this.allProductsCache = [];
    this.filteredProducts = [];
    this.selectedCategories = new Set();
    this.selectedMaterials = new Set();
    this.selectedEquipments = new Set();
    this.selectedCustomers = new Set();
    this.currentSearchQuery = "";
    this.init();
  }

  async init() {
    await this.loadProducts();
    this.setupSearch();
    this.renderWelcomeMessage();
  }

  async loadProducts() {
    const catalogContainer = document.getElementById("catalogContainer");

    if (catalogContainer) {
      catalogContainer.innerHTML =
        '<div class="loading"><p>Загрузка данных из Excel...</p></div>';
    }

    try {
      const data = await window.electronAPI.loadProducts();

      if (!data || typeof data !== "object") {
        throw new Error(
          "Некорректный формат данных, полученных из main процесса."
        );
      }

      this.categories = data;
      this.cacheAllProducts();
      this.filteredProducts = [];

      setTimeout(() => {
        this.renderFilters();
      }, 100);
    } catch (error) {
      console.error("Ошибка загрузки продуктов:", error);
      this.handleError(error);
    }
  }

  cacheAllProducts() {
    this.allProductsCache = [];
    for (const [categoryName, subcategories] of Object.entries(
      this.categories
    )) {
      for (const productsArray of Object.values(subcategories)) {
        if (Array.isArray(productsArray)) {
          productsArray.forEach((product) => {
            this.allProductsCache.push({
              ...product,
              categoryName: categoryName,
            });
          });
        }
      }
    }
  }

  renderWelcomeMessage() {
    const container = document.getElementById("catalogContainer");
    if (!container) return;

    container.innerHTML = `
      <div class="welcome-text">
        <h2 class="welcome-text__title">Добро пожаловать</h2>
        <p class="welcome-text__subtitle">Пожалуйста, выберите фильтры для отображения товаров</p>
      </div>
    `;
  }

  renderFilters() {
    const categories = new Set();
    const materials = new Set();
    const equipments = new Set();
    const customers = new Set();

    this.allProductsCache.forEach((product) => {
      if (product.categoryName) categories.add(product.categoryName);
      if (product.material) materials.add(product.material);
      if (product.equipment) equipments.add(product.equipment);
      if (product.customers) customers.add(product.customers);
    });

    this.renderPicker("categoryPicker", categories);
    this.renderPicker("materialPicker", materials);
    this.renderPicker("equipmentPicker", equipments);
    this.renderPicker("customerPicker", customers);

    this.setupNewFilterEventListeners();
  }

  /**
   * @param {string} selectId
   * @param {Set} items
   */
  renderPicker(selectId, items) {
    const select = document.getElementById(selectId);
    if (!select) return;

    select.innerHTML = '<option value=""><span>Не выбрано</span></option>';

    Array.from(items)
      .sort()
      .forEach((item) => {
        const option = document.createElement("option");
        option.value = item;
        option.textContent = item;
        select.appendChild(option);
      });
  }

  setupNewFilterEventListeners() {
    const pickers = [
      "categoryPicker",
      "materialPicker",
      "equipmentPicker",
      "customerPicker",
    ];
    pickers.forEach((pickerId) => {
      const picker = document.getElementById(pickerId);
      if (picker) {
        picker.addEventListener("change", () => {
          this.updateFilterState();
          this.applyFilters();
        });
      }
    });

    const sizeInputs = ["lengthFilter", "widthFilter", "heightFilter"];
    sizeInputs.forEach((inputId) => {
      const input = document.getElementById(inputId);
      if (input) {
        let timeout;
        input.addEventListener("input", () => {
          clearTimeout(timeout);
          timeout = setTimeout(() => {
            this.updateFilterState();
            this.applyFilters();
          }, 300);
        });
      }
    });

    const clearBtn = document.getElementById("clearFiltersBtn");
    if (clearBtn) {
      clearBtn.addEventListener("click", () => this.clearAllFilters());
    }
  }

  updateFilterState() {
    this.selectedCategories.clear();
    this.selectedMaterials.clear();
    this.selectedEquipments.clear();
    this.selectedCustomers.clear();

    const categoryValue = document.getElementById("categoryPicker")?.value;
    const materialValue = document.getElementById("materialPicker")?.value;
    const equipmentValue = document.getElementById("equipmentPicker")?.value;
    const customerValue = document.getElementById("customerPicker")?.value;

    if (categoryValue) this.selectedCategories.add(categoryValue);
    if (materialValue) this.selectedMaterials.add(materialValue);
    if (equipmentValue) this.selectedEquipments.add(equipmentValue);
    if (customerValue) this.selectedCustomers.add(customerValue);
  }

  clearAllFilters() {
    const pickers = [
      "categoryPicker",
      "materialPicker",
      "equipmentPicker",
      "customerPicker",
    ];
    pickers.forEach((pickerId) => {
      const picker = document.getElementById(pickerId);
      if (picker) picker.value = "";
    });

    const sizeInputs = ["lengthFilter", "widthFilter", "heightFilter"];
    sizeInputs.forEach((inputId) => {
      const input = document.getElementById(inputId);
      if (input) input.value = "";
    });

    this.selectedCategories.clear();
    this.selectedMaterials.clear();
    this.selectedEquipments.clear();
    this.selectedCustomers.clear();
    this.currentSearchQuery = "";

    const searchInput = document.getElementById("searchInput");
    const clearSearchBtn = document.getElementById("clearSearchBtn");
    if (searchInput) {
      searchInput.value = "";
      if (clearSearchBtn) {
        clearSearchBtn.style.display = "none";
      }
    }

    this.renderWelcomeMessage();
  }

  /**
   * @param {string} sizeString
   * @returns {Object}
   */
  parseDimensions(sizeString) {
    if (!sizeString) return { length: 0, width: 0, height: 0 };

    const parts = sizeString
      .split(/[*×xхX]/)
      .map((part) => parseInt(part.trim()) || 0);

    return {
      length: parts[0] || 0,
      width: parts[1] || 0,
      height: parts[2] || 0,
    };
  }

  applyFilters() {
    const hasActiveFilters =
      this.selectedCategories.size > 0 ||
      this.selectedMaterials.size > 0 ||
      this.selectedEquipments.size > 0 ||
      this.selectedCustomers.size > 0 ||
      document.getElementById("lengthFilter")?.value ||
      document.getElementById("widthFilter")?.value ||
      document.getElementById("heightFilter")?.value ||
      this.currentSearchQuery.trim() !== "";

    if (!hasActiveFilters) {
      this.renderWelcomeMessage();
      return;
    }

    let filteredProducts = [...this.allProductsCache];

    if (this.currentSearchQuery.trim()) {
      const searchTerm = this.currentSearchQuery.toLowerCase().trim();
      filteredProducts = filteredProducts.filter(
        (product) =>
          (product.name && product.name.toLowerCase().includes(searchTerm)) ||
          (product.drawingNumber &&
            product.drawingNumber.toLowerCase().includes(searchTerm)) ||
          (product.description &&
            product.description.toLowerCase().includes(searchTerm))
      );
    }

    if (this.selectedCategories.size > 0) {
      filteredProducts = filteredProducts.filter((product) =>
        this.selectedCategories.has(product.categoryName)
      );
    }

    if (this.selectedMaterials.size > 0) {
      filteredProducts = filteredProducts.filter((product) =>
        this.selectedMaterials.has(product.material)
      );
    }

    if (this.selectedEquipments.size > 0) {
      filteredProducts = filteredProducts.filter((product) =>
        this.selectedEquipments.has(product.equipment)
      );
    }

    if (this.selectedCustomers.size > 0) {
      filteredProducts = filteredProducts.filter((product) =>
        this.selectedCustomers.has(product.customers)
      );
    }

    const lengthValue =
      parseInt(document.getElementById("lengthFilter")?.value) || null;
    const widthValue =
      parseInt(document.getElementById("widthFilter")?.value) || null;
    const heightValue =
      parseInt(document.getElementById("heightFilter")?.value) || null;

    if (lengthValue !== null || widthValue !== null || heightValue !== null) {
      filteredProducts = filteredProducts.filter((product) => {
        const size = product.typeSize || "";
        const dimensions = this.parseDimensions(size);

        return (
          (lengthValue === null || dimensions.length === lengthValue) &&
          (widthValue === null || dimensions.width === widthValue) &&
          (heightValue === null || dimensions.height === heightValue)
        );
      });
    }

    this.filteredProducts = filteredProducts;
    this.renderFilteredProducts();
  }

  setupSearch() {
    const searchInput = document.getElementById("searchInput");
    const clearSearchBtn = document.getElementById("clearSearchBtn");

    if (searchInput && clearSearchBtn) {
      let searchTimeout;

      searchInput.addEventListener("input", (e) => {
        const value = e.target.value.trim();
        clearSearchBtn.style.display = value ? "flex" : "none";

        clearTimeout(searchTimeout);
        searchTimeout = setTimeout(() => {
          this.currentSearchQuery = value;
          this.applyFilters();
        }, 300);
      });

      clearSearchBtn.addEventListener("click", () => {
        searchInput.value = "";
        clearSearchBtn.style.display = "none";
        this.currentSearchQuery = "";
        this.applyFilters();
      });
    }
  }

  renderFilteredProducts() {
    const container = document.getElementById("catalogContainer");
    if (!container) return;

    if (this.filteredProducts.length === 0) {
      container.innerHTML = `
        <div class="no-results">
          <p>По заданным критериям ничего не найдено</p>
          <button id="clearAllFiltersBtn" class="btn btn-secondary" style="margin-top: 12px;">
            Сбросить все фильтры
          </button>
        </div>
      `;

      document
        .getElementById("clearAllFiltersBtn")
        ?.addEventListener("click", () => this.clearAllFilters());
      return;
    }

    this.renderProductsGrid(container, this.filteredProducts);
  }

  /**
   * @param {HTMLElement} container
   * @param {Array} productsList
   */
  renderProductsGrid(container, productsList) {
    if (!container) return;

    let productsHtml = '<div class="products-grid">';
    productsList.forEach((product) => {
      productsHtml += this.renderProductCard(product);
    });
    productsHtml += "</div>";

    container.innerHTML = productsHtml;

    const productCards = container.querySelectorAll(".product-card");
    productCards.forEach((card, index) => {
      card.addEventListener("click", () => {
        const product = productsList[index];
        this.showProductDetails(product);
      });
    });
  }

  /**
   * @param {Object} product
   * @returns {string}
   */
  renderProductCard(product) {
    let imageHtml = '<div class="no-image">Нет изображения</div>';
    if (product.image) {
      // Просто используем путь как есть - Electron сам найдет файл
      const imgSrc = product.image;
      imageHtml = `<img src="${imgSrc}" alt="${
        product.name || "Без наименования"
      }" onerror="this.parentElement.innerHTML='<div class=\\'no-image\\'>Нет изображения</div>'">`;
    }

    return `
    <div class="product-card">
      <div class="product-image">${imageHtml}</div>
      <div class="product-info">
        <div class="product-name">${product.name || "Без наименования"}</div>
        <div class="product-category">Категория: <span>${
          product.categoryName || "Не указана"
        }</span></div>
        <div class="product-type-size">Типоразмер: <span>${
          product.typeSize || "Не указан"
        }</span></div>
        <div class="product-cell-slot">Ячейка/щель: <span>${
          product.cellSlot || "Не указано"
        }</span></div>
        <div class="product-material">Материал: <span>${
          product.material || "Не указан"
        }</span></div>
        <div class="product-equipment">Оборудование: <span>${
          product.equipment || "Не указано"
        }</span></div>
        <div class="product-customers">Заказчики: <span>${
          product.customers || "Не указаны"
        }</span></div>
      </div>
    </div>
  `;
  }

  /**
   * @param {Object} product
   * @returns {string}
   */
  renderFileLinks(product) {
    const links = [];

    if (product.drawing) {
      const drawingSrc = product.drawing;
      links.push(
        `<a href="${drawingSrc}" target="_blank" class="file-link">Открыть чертеж</a>`
      );
    }

    if (product.model3d) {
      const modelSrc = product.model3d;
      links.push(
        `<a href="${modelSrc}" target="_blank" class="file-link">3D Модель</a>`
      );
    }

    if (links.length > 0) {
      return `
      <div class="product-files">
        <h3>Файлы:</h3>
        <div class="file-links">${links.join("")}</div>
      </div>
    `;
    }
    return "";
  }

  /**
   * @param {Object} product
   */
  showProductDetails(product) {
    const container = document.getElementById("catalogContainer");
    if (!container) return;

    const fileLinksHtml = this.renderFileLinks(product);

    let detailImageHtml = '<div class="no-image">Нет изображения</div>';
    if (product.image) {
      const imgSrc = product.image;
      detailImageHtml = `<img src="${imgSrc}" alt="${
        product.name || "Без наименования"
      }" onerror="this.outerHTML='<div class=\\'no-image\\'>Нет изображения</div>'">`;
    }

    container.innerHTML = `
    <div class="product-details-view">
      <button id="product-detail-back-button" class="btn btn-secondary btn-back">🡠 Назад к списку</button>
     
      <div class="product-details-view__container">
        <div class="product-details-view__container_left">
          <div class="product-detail-image">${detailImageHtml}</div>
        </div>

        <div class="product-details-view__container_right">
          <div class="product-detail-name"><h2>${
            product.name || "Без наименования"
          }</h2></div>

          <div class="product_info__group">
            <div class="product-detail-category"><strong>Категория:</strong><span>${
              product.categoryName || "Не указана"
            }</span></div>
            <div class="product-detail-type-size"><strong>Типоразмер:</strong><span>${
              product.typeSize || "Не указан"
            }</span></div>
            <div class="product-detail-cell-slot"><strong>Ячейка/щель:</strong><span>${
              product.cellSlot || "Не указано"
            }</span></div>
            <div class="product-detail-material"><strong>Материал:</strong><span>${
              product.material || "Не указан"
            }</span></div>
            <div class="product-detail-equipment"><strong>Оборудование:</strong><span>${
              product.equipment || "Не указано"
            }</span></div>
            <div class="product-detail-customers"><strong>Заказчики:</strong><span>${
              product.customers || "Не указаны"
            }</span></div>
            <div class="product-detail-drawing-number"><strong>Номер чертежа:</strong><span>${
              product.drawingNumber || "Не указан"
            }</span></div>
          </div>

          ${fileLinksHtml}

          <div class="product-detail-description">
            <h3>Описание:</h3>
            <p>${product.description || "Описание отсутствует."}</p>
          </div>
        </div>
      </div>
    </div>
  `;

    document
      .getElementById("product-detail-back-button")
      ?.addEventListener("click", () => {
        this.applyFilters();
      });
  }

  /**
   * @param {Object} product
   * @returns {string}
   */
  renderFileLinks(product) {
    const links = [];
    if (product.drawing) {
      const drawingSrc = product.drawing.startsWith("/")
        ? `.${product.drawing}`
        : product.drawing;
      links.push(
        `<a href="${drawingSrc}" target="_blank" class="file-link">Открыть чертеж</a>`
      );
    }
    if (product.model3d) {
      const modelSrc = product.model3d.startsWith("/")
        ? `.${product.model3d}`
        : product.model3d;
      links.push(
        `<a href="${modelSrc}" target="_blank" class="file-link">3D Модель</a>`
      );
    }

    if (links.length > 0) {
      return `
        <div class="product-files">
          <h3>Файлы:</h3>
          <div class="file-links">${links.join("")}</div>
        </div>
      `;
    }
    return "";
  }

  /**
   * @param {Error} error
   */
  handleError(error) {
    const container = document.getElementById("catalogContainer");
    if (container) {
      container.innerHTML = `
        <div class="error">
          <p>Ошибка загрузки данных</p>
          <p>${error.message || "Произошла неизвестная ошибка"}</p>
          <button onclick="window.catalog.loadProducts()" class="btn btn-primary" style="margin-top: 12px;">
            Повторить попытку
          </button>
        </div>
      `;
    }
  }
}

document.addEventListener("DOMContentLoaded", () => {
  window.catalog = new ProductCatalog();
});
