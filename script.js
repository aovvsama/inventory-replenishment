class InventoryReplenishmentGenerator {
    constructor() {
        this.sizeOrder = {
            'XXS': 1, 'XS': 2, 'S': 3, 'M': 4, 'L': 5, 'XL': 6, 'XXL': 7,
    '28': 8, '29': 9, '30': 10, '31': 11, '32': 12, '33': 13,
    '34': 14, '36': 15, '38': 16, 'ONS': 17
        };
        this.processedData = null;
        this.originalData = null;
        this.stockMode = null;
        this.dataStats = null;
        
        this.initializeEventListeners();
    }

    initializeEventListeners() {
        const fileInput = document.getElementById('fileInput');
        const uploadArea = document.getElementById('uploadArea');

        fileInput.addEventListener('change', (e) => {
            if (e.target.files.length > 0) {
                this.handleFileSelect(e.target.files[0]);
            }
        });

        uploadArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            uploadArea.classList.add('dragover');
        });

        uploadArea.addEventListener('dragleave', () => {
            uploadArea.classList.remove('dragover');
        });

        uploadArea.addEventListener('drop', (e) => {
            e.preventDefault();
            uploadArea.classList.remove('dragover');
            if (e.dataTransfer.files.length > 0) {
                this.handleFileSelect(e.dataTransfer.files[0]);
            }
        });
    }

    async handleFileSelect(file) {
        if (!file.name.match(/\.(xlsx|xls)$/)) {
            alert('请选择Excel文件（.xlsx 或 .xls 格式）');
            return;
        }

        this.showProgress();
        this.updateProgress(10, '正在读取Excel文件...');

        try {
            const data = await this.readExcelFile(file);
            this.originalData = data;
            this.updateProgress(40, '正在处理数据...');
            
            const result = this.processData(data);
            this.updateProgress(70, '正在生成文档...');
            
            this.processedData = result.products;
            this.stockMode = result.mode;
            this.dataStats = result.stats;
            this.updateProgress(100, '处理完成！');
            
            this.showResult();
        } catch (error) {
            this.showError(error.message);
        }
    }

    readExcelFile(file) {
        return new Promise((resolve, reject) => {
            const reader = new FileReader();
            
            reader.onload = function(e) {
                try {
                    const data = new Uint8Array(e.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheetName = workbook.SheetNames[0];
                    const worksheet = workbook.Sheets[firstSheetName];
                    const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: '' });
                    resolve(jsonData);
                } catch (error) {
                    reject(new Error('读取Excel文件失败：' + error.message));
                }
            };
            
            reader.onerror = function() {
                reject(new Error('读取文件失败'));
            };
            reader.readAsArrayBuffer(file);
        });
    }

    cleanText(value) {
        if (value === null || value === undefined) {
            return '';
        }
        return value.toString().trim();
    }

    parseStock(value) {
        if (typeof value === 'number') {
            return Number.isFinite(value) ? value : 0;
        }
        const cleaned = this.cleanText(value).replace(/,/g, '');
        if (cleaned === '') {
            return 0;
        }
        const parsed = parseFloat(cleaned);
        return Number.isFinite(parsed) ? parsed : 0;
    }

    getStockModeLabel() {
        return this.stockMode === 'new'
            ? '正常品仓 · 可用库存 > 0'
            : '总库存 > 0（兼容旧表回退）';
    }

    processData(data) {
        if (!data || data.length === 0) {
            throw new Error('Excel文件中没有数据');
        }

        const availableColumns = Object.keys(data[0]);
        const hasNewColumns = availableColumns.includes('仓库名称') && availableColumns.includes('可用库存');
        const hasLegacyColumn = availableColumns.includes('总库存');

        if (!hasNewColumns && !hasLegacyColumn) {
            throw new Error('缺少可用的库存列：需要「仓库名称 + 可用库存」，或旧表的「总库存」。\n\n检测到的列名：' + availableColumns.join(', '));
        }

        const mode = hasNewColumns ? 'new' : 'legacy';
        const stockColumn = hasNewColumns ? '可用库存' : '总库存';
        const requiredColumns = ['商品条码', 'Color', 'Size', stockColumn];
        if (hasNewColumns) {
            requiredColumns.push('仓库名称');
        }

        const missingColumns = requiredColumns.filter(columnName => !availableColumns.includes(columnName));
        if (missingColumns.length > 0) {
            throw new Error('缺少必需的列：' + missingColumns.join(', ') + '\n\n检测到的列名：' + availableColumns.join(', '));
        }

        const stats = {
            mode: mode,
            totalRows: data.length,
            includedRows: 0,
            excludedRows: 0,
            nonNormalWarehouseRows: 0,
            missingFieldRows: 0,
            zeroStockRows: 0,
            duplicateSizeRows: 0,
            vRows: 0,
            vwRows: 0,
            otherRows: 0
        };

        const grouped = {};

        data.forEach(row => {
            if (hasNewColumns && this.cleanText(row['仓库名称']) !== '正常品仓') {
                stats.nonNormalWarehouseRows += 1;
                stats.excludedRows += 1;
                return;
            }

            const productCode = this.cleanText(row['商品条码']);
            const color = this.cleanText(row['Color']);
            const size = this.cleanText(row['Size']);

            if (!productCode || !color || !size) {
                stats.missingFieldRows += 1;
                stats.excludedRows += 1;
                return;
            }

            const stock = this.parseStock(row[stockColumn]);
            if (!(stock > 0)) {
                stats.zeroStockRows += 1;
                stats.excludedRows += 1;
                return;
            }

            stats.includedRows += 1;
            if (productCode.startsWith('VW')) {
                stats.vwRows += 1;
            } else if (productCode.startsWith('V')) {
                stats.vRows += 1;
            } else {
                stats.otherRows += 1;
            }

            const key = productCode + '_' + color;
            if (!grouped[key]) {
                grouped[key] = {
                    productCode: productCode,
                    color: color,
                    sizes: new Map()
                };
            }
            if (grouped[key].sizes.has(size)) {
                stats.duplicateSizeRows += 1;
            }
            grouped[key].sizes.set(size, stock);
        });

        const products = Object.values(grouped).map(item => ({
            productCode: item.productCode,
            color: item.color,
            sizes: this.sortSizesWithStock(Array.from(item.sizes.entries()))
        }));

        if (products.length === 0) {
            throw new Error('没有找到有效的产品数据，请检查库存口径和列名');
        }

        stats.productCombos = products.length;
        stats.products = new Set(products.map(item => item.productCode)).size;

        return {
            products: products,
            mode: mode,
            stats: stats,
            stockColumn: stockColumn
        };
    }

    sortSizesWithStock(sizeStockPairs) {
        const getSizeKey = (size) => {
            const sizeStr = size.toUpperCase().trim();
            
            if (this.sizeOrder.hasOwnProperty(sizeStr)) {
                return this.sizeOrder[sizeStr];
            }
            
            if (!isNaN(sizeStr) && sizeStr !== '') {
                return parseInt(sizeStr) + 100;
            }
            
            return 999;
        };

        return sizeStockPairs.sort((a, b) => getSizeKey(a[0]) - getSizeKey(b[0]));
    }

    sortProductsByCode(products) {
        return products.sort((a, b) => {
            const codeA = a.productCode.toString();
            const codeB = b.productCode.toString();
            return codeA.localeCompare(codeB);
        });
    }

    separateVandVWProducts(data) {
        const vProducts = [];
        const vwProducts = [];

        data.forEach(item => {
            const productCode = item.productCode.toString();
            if (productCode.startsWith('VW')) {
                vwProducts.push(item);
            } else {
                vProducts.push(item);
            }
        });

        return {
            vProducts: this.sortProductsByCode(vProducts),
            vwProducts: this.sortProductsByCode(vwProducts)
        };
    }

    groupProductsByCode(products) {
        const grouped = {};
        products.forEach(product => {
            if (!grouped[product.productCode]) {
                grouped[product.productCode] = [];
            }
            grouped[product.productCode].push(product);
        });

        const result = [];
        Object.keys(grouped).forEach(code => {
            const items = grouped[code];
            
            result.push({
                ...items[0],
                showCode: true
            });
            
            for (let i = 1; i < items.length; i++) {
                result.push({
                    ...items[i],
                    showCode: false
                });
            }
        });

        return result;
    }

    createStockModeParagraph() {
        return new docx.Paragraph({
            children: [
                new docx.TextRun({
                    text: '库存口径：' + this.getStockModeLabel(),
                    size: 12,
                    color: '666666',
                    font: '微软雅黑'
                })
            ],
            alignment: docx.AlignmentType.CENTER,
            spacing: { after: 160 }
        });
    }

    // 主要的Word文档生成方法（使用正确的分页逻辑）
    generateWordDocument() {
        const separatedProducts = this.separateVandVWProducts(this.processedData);
        const vProducts = separatedProducts.vProducts;
        const vwProducts = separatedProducts.vwProducts;
        
        const docChildren = [];
        const rowsPerPage = 44; // 每页44行内容

        // 处理V系列产品
        if (vProducts.length > 0) {
            // 添加MENS标题
            docChildren.push(
                new docx.Paragraph({
                    children: [
                        new docx.TextRun({
                            text: "MENS audit list",
                            bold: true,
                            size: 22,
                            font: "微软雅黑"
                        })
                    ],
                    alignment: docx.AlignmentType.CENTER,
                    spacing: { after: 200 }
                })
            );
            docChildren.push(this.createStockModeParagraph());

            const vGroupedProducts = this.groupProductsByCode(vProducts);
            this.createPagedContent(docChildren, vGroupedProducts, rowsPerPage, true);
        }

        // 在VW系列开始前添加分页符
        if (vwProducts.length > 0) {
            docChildren.push(new docx.Paragraph({ children: [new docx.PageBreak()] }));
            
            // 添加WOMENS标题
            docChildren.push(
                new docx.Paragraph({
                    children: [
                        new docx.TextRun({
                            text: "WOMENS audit list",
                            bold: true,
                            size: 22,
                            font: "微软雅黑"
                        })
                    ],
                    alignment: docx.AlignmentType.CENTER,
                    spacing: { after: 200 }
                })
            );
            docChildren.push(this.createStockModeParagraph());

            const vwGroupedProducts = this.groupProductsByCode(vwProducts);
            this.createPagedContent(docChildren, vwGroupedProducts, rowsPerPage, true);
        }

        const doc = new docx.Document({
            sections: [{
                properties: {
                    page: {
                        size: {
                            width: 11906,  // A4纵向
                            height: 16838
                        },
                        margin: {
                            top: 500,
                            right: 500,
                            bottom: 500,
                            left: 500
                        }
                    },
                    pageOrientation: docx.PageOrientation.PORTRAIT  // 纵向页面
                },
                children: docChildren
            }]
        });

        return doc;
    }

    // 分页内容创建方法
    createPagedContent(docChildren, groupedProducts, rowsPerPage, showHeader) {
        const totalItems = groupedProducts.length;
        const itemsPerPage = rowsPerPage * 2; // 每页左右两栏共90个产品项
        const totalPages = Math.ceil(totalItems / itemsPerPage);

        let currentPage = 1;
        let startIndex = 0;

        while (startIndex < totalItems) {
            const endIndex = Math.min(startIndex + itemsPerPage, totalItems);
            const currentPageData = groupedProducts.slice(startIndex, endIndex);
            
            // 分割左右栏数据
            const leftColumnData = currentPageData.slice(0, rowsPerPage);
            const rightColumnData = currentPageData.slice(rowsPerPage, rowsPerPage * 2);

            // 创建表格
            const table = this.createPagedTable(
                leftColumnData, 
                rightColumnData, 
                showHeader && currentPage === 1, // 只在第一页显示表头
                currentPage,
                totalPages
            );
            
            docChildren.push(table);

            // 如果不是最后一页，添加分页符
            if (endIndex < totalItems) {
                docChildren.push(new docx.Paragraph({ children: [new docx.PageBreak()] }));
            }

            startIndex = endIndex;
            currentPage++;
        }
    }

    // 创建分页表格
    createPagedTable(leftColumnData, rightColumnData, showHeader, currentPage, totalPages) {
        const maxRows = Math.max(leftColumnData.length, rightColumnData.length);
        const tableRows = [];

        // 添加表头（只在需要时显示）
        if (showHeader) {
            const headerRow = new docx.TableRow({
                children: [
                    this.createTableCell("商品条码", true, "10%"),
                    this.createTableCell("颜色", true, "6%"),
                    this.createTableCell("尺码", true, "39%"),
                    this.createTableCell("商品条码", true, "10%"),
                    this.createTableCell("颜色", true, "6%"),
                    this.createTableCell("尺码", true, "39%")
                ],
                height: {
                    value: 300,
                    rule: docx.HeightRule.EXACT
                }
            });
            tableRows.push(headerRow);
        }

        // 填充数据行
        for (let i = 0; i < maxRows; i++) {
            const leftProduct = leftColumnData[i];
            const rightProduct = rightColumnData[i];
            const bgColor = i % 2 === 0 ? "F8F8F8" : "FFFFFF";

            const row = new docx.TableRow({
                children: [
                    this.createProductCell(leftProduct, bgColor, "10%"),
                    this.createColorCell(leftProduct, bgColor, "6%"),
                    this.createSizesCell(leftProduct, bgColor, "39%"),
                    this.createProductCell(rightProduct, bgColor, "10%"),
                    this.createColorCell(rightProduct, bgColor, "6%"),
                    this.createSizesCell(rightProduct, bgColor, "39%")
                ],
                height: {
                    value: 280,
                    rule: docx.HeightRule.EXACT
                }
            });
            tableRows.push(row);
        }

        // 添加页码行
        const pageNumberRow = new docx.TableRow({
            children: [
                new docx.TableCell({
                    columnSpan: 6,
                    children: [
                        new docx.Paragraph({
                            children: [
                                new docx.TextRun({
                                    text: `第 ${currentPage} 页 / 共 ${totalPages} 页`,
                                    size: 12,
                                    font: "微软雅黑"
                                })
                            ],
                            alignment: docx.AlignmentType.RIGHT,
                            spacing: { before: 100, after: 100 }
                        })
                    ],
                    shading: { fill: "FFFFFF" }
                })
            ]
        });
        tableRows.push(pageNumberRow);

        const table = new docx.Table({
            width: {
                size: 100,
                type: docx.WidthType.PERCENTAGE
            },
            columnWidths: [10, 6, 39, 10, 6, 39],
            borders: {
                top: { style: docx.BorderStyle.SINGLE, size: 1, color: "000000" },
                bottom: { style: docx.BorderStyle.SINGLE, size: 1, color: "000000" },
                left: { style: docx.BorderStyle.SINGLE, size: 1, color: "000000" },
                right: { style: docx.BorderStyle.SINGLE, size: 1, color: "000000" },
                insideHorizontal: { style: docx.BorderStyle.SINGLE, size: 0.5, color: "E0E0E0" },
                insideVertical: { style: docx.BorderStyle.SINGLE, size: 0.5, color: "E0E0E0" }
            },
            rows: tableRows
        });

        return table;
    }

    createTableCell(text, isHeader, width) {
        const widthValue = parseInt(width);
        return new docx.TableCell({
            width: { size: widthValue, type: docx.WidthType.PERCENTAGE },
            margins: { 
                top: 40,
                bottom: 40, 
                left: 40, 
                right: 40 
            },
            shading: isHeader ? { fill: "E8E8E8" } : undefined,
            verticalAlign: docx.VerticalAlign.CENTER,
            children: [
                new docx.Paragraph({
                    children: [
                        new docx.TextRun({
                            text: text,
                            size: 14,
                            font: "微软雅黑",
                            bold: isHeader
                        })
                    ],
                    alignment: docx.AlignmentType.LEFT,
                    spacing: { 
                        line: 200,
                        before: 0,
                        after: 0
                    }
                })
            ]
        });
    }

    createProductCell(product, bgColor, width) {
        const text = product ? (product.showCode ? product.productCode : "") : "";
        const cell = this.createTableCell(text, false, width);
        cell.shading = { fill: bgColor };
        return cell;
    }

    createColorCell(product, bgColor, width) {
        const text = product ? product.color : "";
        const cell = this.createTableCell(text, false, width);
        cell.shading = { fill: bgColor };
        return cell;
    }

    createSizesCell(product, bgColor, width) {
        if (!product) {
            return this.createTableCell("", false, width);
        }

        const paragraphChildren = [];
        const sizesWithStock = product.sizes;
        
        sizesWithStock.forEach((sizeStock, index) => {
            const size = sizeStock[0];
            const stock = sizeStock[1];
            const sizeText = size + "(" + stock + ")";
            const separator = index < sizesWithStock.length - 1 ? " " : "";
            
            if (stock < 2) {
                paragraphChildren.push(
                    new docx.TextRun({
                        text: sizeText,
                        color: "FF0000",
                        bold: true,
                        size: 14,
                        font: "微软雅黑"
                    })
                );
            } else {
                paragraphChildren.push(
                    new docx.TextRun({
                        text: sizeText,
                        color: "000000",
                        size: 14,
                        font: "微软雅黑"
                    })
                );
            }
            
            if (separator) {
                paragraphChildren.push(
                    new docx.TextRun({
                        text: separator,
                        color: "000000",
                        size: 14,
                        font: "微软雅黑"
                    })
                );
            }
        });

        const cell = new docx.TableCell({
            width: { size: parseInt(width), type: docx.WidthType.PERCENTAGE },
            margins: { 
                top: 40,
                bottom: 40, 
                left: 40, 
                right: 40 
            },
            shading: { fill: bgColor },
            verticalAlign: docx.VerticalAlign.CENTER,
            children: [
                new docx.Paragraph({
                    children: paragraphChildren,
                    alignment: docx.AlignmentType.LEFT,
                    spacing: { 
                        line: 200,
                        before: 0,
                        after: 0
                    }
                })
            ]
        });

        return cell;
    }

    async downloadWordDocument() {
        try {
            this.updateProgress(80, '正在生成Word文档...');
            
            const doc = await this.generateWordDocument();
            
            const blob = await docx.Packer.toBlob(doc);
            const timestamp = new Date().toISOString().slice(0, 10).replace(/-/g, '');
            saveAs(blob, '补货清单_' + timestamp + '.docx');
            
        } catch (error) {
            console.error('生成Word文档失败:', error);
            alert('生成Word文档失败: ' + error.message);
        }
    }

    showProgress() {
        document.getElementById('uploadArea').style.display = 'none';
        document.getElementById('progressArea').style.display = 'block';
        document.getElementById('resultArea').style.display = 'none';
    }

    updateProgress(percent, text) {
        document.getElementById('progressFill').style.width = percent + '%';
        document.getElementById('progressText').textContent = text;
    }

    showResult() {
        const data = this.processedData || [];
        const stats = this.dataStats || {};
        const separatedProducts = this.separateVandVWProducts(data);
        const vProducts = separatedProducts.vProducts;
        const vwProducts = separatedProducts.vwProducts;
        const modeLabel = this.getStockModeLabel();

        const excludedDetail = stats.mode === 'new'
            ? '   - 非正常品仓：' + stats.nonNormalWarehouseRows + '\n' +
              '   - 库存 ≤ 0：' + stats.zeroStockRows + '\n' +
              '   - 缺失字段：' + stats.missingFieldRows
            : '   - 库存 ≤ 0：' + stats.zeroStockRows + '\n' +
              '   - 缺失字段：' + stats.missingFieldRows;

        const resultText = '处理完成！\n' +
                         '库存口径：' + modeLabel + '\n' +
                         '共找到 ' + stats.productCombos + ' 个产品组合（商品 ' + stats.products + ' 个）\n' +
                         'V系列: ' + vProducts.length + ' 个（纳入行 ' + stats.vRows + '）\n' +
                         'VW系列: ' + vwProducts.length + ' 个（纳入行 ' + stats.vwRows + '）\n\n' +
                         '质量统计：\n' +
                         '• 原始行数：' + stats.totalRows + '\n' +
                         '• 纳入行数：' + stats.includedRows + '\n' +
                         '• 被过滤行数：' + stats.excludedRows + '\n' +
                         excludedDetail + '\n' +
                         '• 重复尺码行：' + stats.duplicateSizeRows + '\n\n' +
                         '优化特性：\n' +
                         '• 只显示有库存的尺码\n' +
                         '• 库存<2 的尺码显示为红色\n' +
                         '• single size run 版';
        
        document.getElementById('resultText').innerHTML = resultText.replace(/\n/g, '<br>');
        
        document.getElementById('progressArea').style.display = 'none';
        document.getElementById('resultArea').style.display = 'block';
        
        document.getElementById('downloadBtn').onclick = () => this.downloadWordDocument();
    }

    showError(message) {
        document.getElementById('progressArea').style.display = 'none';
        document.getElementById('uploadArea').style.display = 'block';
        alert('错误：' + message);
    }
}

// 全局函数
function resetApp() {
    document.getElementById('fileInput').value = '';
    document.getElementById('uploadArea').style.display = 'block';
    document.getElementById('progressArea').style.display = 'none';
    document.getElementById('resultArea').style.display = 'none';
    if (app) {
        app.processedData = null;
        app.originalData = null;
        app.stockMode = null;
        app.dataStats = null;
    }
}

let app;
document.addEventListener('DOMContentLoaded', function() {
    app = new InventoryReplenishmentGenerator();
});