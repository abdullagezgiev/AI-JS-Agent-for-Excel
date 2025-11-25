const TelegramBot = require('node-telegram-bot-api');
const ExcelJS = require('exceljs');
require('dotenv').config();

class ExcelAIAgent {
    constructor() {
        this.bot = new TelegramBot(process.env.TELEGRAM_TOKEN, { polling: true });
        this.setupHandlers();
        console.log('🤖 Excel анализатор запущен...');
    }

    setupHandlers() {
        this.bot.onText(/\/start/, (msg) => {
            this.bot.sendMessage(msg.chat.id, 
                '📊 Отправьте Excel файл для анализа продаж и финансов',
                { parse_mode: 'Markdown' }
            );
        });

        this.bot.on('document', async (msg) => {
            const chatId = msg.chat.id;
            const fileId = msg.document.file_id;
            const fileName = msg.document.file_name;

            if (!fileName.match(/\.(xlsx|xls)$/i)) {
                this.bot.sendMessage(chatId, '❌ Отправьте Excel файл (.xlsx или .xls)');
                return;
            }

            try {
                await this.bot.sendMessage(chatId, '🔄 Анализирую данные...');
                const fileStream = this.bot.getFileStream(fileId);
                const analysisResult = await this.analyzeExcelFile(fileStream, fileName);
                await this.bot.sendMessage(chatId, analysisResult, { parse_mode: 'Markdown' });
            } catch (error) {
                await this.bot.sendMessage(chatId, `❌ Ошибка: ${error.message}`);
            }
        });
    }

    async analyzeExcelFile(fileStream, filename) {
        const workbook = new ExcelJS.Workbook();
        await workbook.xlsx.read(fileStream);
        const worksheet = workbook.worksheets[0];
        
        console.log('📊 Анализирую файл:', filename);
        
        const analysis = await this.smartAnalysis(worksheet);
        return this.formatResult(analysis, filename);
    }

    async smartAnalysis(worksheet) {
        const data = [];
        const columns = [];
        
        // Получаем заголовки из первой строки
        worksheet.getRow(1).eachCell((cell) => {
            columns.push(cell.value?.toString() || 'Колонка');
        });

        console.log('📋 Колонки:', columns);

        // Собираем данные
        for (let i = 2; i <= worksheet.rowCount; i++) {
            const row = worksheet.getRow(i);
            const rowData = {};
            let isEmpty = true;
            
            columns.forEach((col, index) => {
                const cell = row.getCell(index + 1);
                rowData[col] = cell.value;
                if (cell.value !== null && cell.value !== undefined && cell.value !== '') {
                    isEmpty = false;
                }
            });
            
            if (!isEmpty) {
                data.push(rowData);
            }
        }

        console.log('📈 Обработано строк:', data.length);

        // Анализ данных
        return this.analyzeData(data, columns);
    }

    analyzeData(data, columns) {
        const result = {
            totalRows: data.length,
            columns: columns,
            financial: {},
            sales: {},
            customers: {},
            products: {},
            issues: []
        };

        // Находим ключевые колонки
        const priceCol = columns.find(col => col.toLowerCase().includes('цена'));
        const quantityCol = columns.find(col => 
            col.toLowerCase().includes('количеств') || 
            col.toLowerCase().includes('кол-во')
        );
        const productCol = columns.find(col => 
            col.toLowerCase().includes('товар') || 
            col.toLowerCase().includes('продукт')
        );
        const customerCol = columns.find(col => 
            col.toLowerCase().includes('клиент') || 
            col.toLowerCase().includes('покупатель')
        );

        // 
        console.log('🔍 Найдены колонки:', { priceCol, quantityCol, productCol, customerCol });

        // РАСЧЕТ ВЫРУЧКИ
        let totalRevenue = 0;
        let totalQuantity = 0;

        data.forEach(row => {
            const quantity = this.parseNumber(row[quantityCol]) || 0;
            const price = this.parseNumber(row[priceCol]) || 0;
            const revenue = quantity * price;
            
            totalRevenue += revenue;
            totalQuantity += quantity;
        });

        result.sales.totalRevenue = totalRevenue;
        result.sales.totalQuantity = totalQuantity;
        result.sales.averagePrice = totalQuantity > 0 ? totalRevenue / totalQuantity : 0;

        // Анализ клиентов
        if (customerCol) {
            const customers = {};
            data.forEach(row => {
                const customer = row[customerCol];
                if (customer) {
                    if (!customers[customer]) customers[customer] = 0;
                    const quantity = this.parseNumber(row[quantityCol]) || 0;
                    const price = this.parseNumber(row[priceCol]) || 0;
                    customers[customer] += quantity * price;
                }
            });
            
            result.customers.total = Object.keys(customers).length;
            result.customers.top = Object.entries(customers)
                .sort((a, b) => b[1] - a[1])
                .slice(0, 3);
        }

        // Анализ товаров
        if (productCol) {
            const products = {};
            data.forEach(row => {
                const product = row[productCol];
                if (product) {
                    if (!products[product]) products[product] = { revenue: 0, quantity: 0 };
                    const quantity = this.parseNumber(row[quantityCol]) || 0;
                    const price = this.parseNumber(row[priceCol]) || 0;
                    products[product].revenue += quantity * price;
                    products[product].quantity += quantity;
                }
            });
            
            result.products.total = Object.keys(products).length;
            result.products.top = Object.entries(products)
                .sort((a, b) => b[1].revenue - a[1].revenue)
                .slice(0, 3);
        }

        // Финансовые показатели
        if (priceCol) {
            const prices = data.map(row => this.parseNumber(row[priceCol])).filter(p => p > 0);
            if (prices.length > 0) {
                result.financial.avgPrice = prices.reduce((a, b) => a + b, 0) / prices.length;
                result.financial.minPrice = Math.min(...prices);
                result.financial.maxPrice = Math.max(...prices);
            }
        }

        // Поиск проблем
        columns.forEach(col => {
            const missing = data.filter(row => 
                row[col] === null || row[col] === undefined || row[col] === ''
            ).length;
            if (missing > 0) {
                result.issues.push(`${col}: ${missing} пропусков`);
            }
        });

        return result;
    }

    parseNumber(value) {
        if (typeof value === 'number') return value;
        if (typeof value === 'string') {
            // Убираем все не-цифры кроме точки и запятой
            const clean = value.replace(/[^\d,.]/g, '').replace(',', '.');
            const num = parseFloat(clean);
            return isNaN(num) ? null : num;
        }
        return null;
    }

    formatResult(analysis, filename) {
        let result = `📊 **АНАЛИЗ: ${filename}**\n\n`;
        
        result += `📈 **ОСНОВНЫЕ ПОКАЗАТЕЛИ:**\n`;
        result += `• Строк данных: ${analysis.totalRows}\n`;
        result += `• Общая выручка: ${analysis.sales.totalRevenue.toLocaleString('ru-RU')} руб\n`;
        result += `• Общее количество: ${analysis.sales.totalQuantity} шт\n`;
        
        if (analysis.sales.averagePrice > 0) {
            result += `• Средняя цена: ${analysis.sales.averagePrice.toLocaleString('ru-RU')} руб\n`;
        }

        if (analysis.customers.total > 0) {
            result += `\n👥 **КЛИЕНТЫ:** ${analysis.customers.total} уникальных\n`;
            if (analysis.customers.top.length > 0) {
                result += `• Топ клиенты: ${analysis.customers.top.map(([name, revenue]) => 
                    `${name} (${revenue.toLocaleString('ru-RU')} руб)`
                ).join(', ')}\n`;
            }
        }

        if (analysis.products.total > 0) {
            result += `\n📦 **ТОВАРЫ:** ${analysis.products.total} наименований\n`;
            if (analysis.products.top.length > 0) {
                result += `• Топ товары: ${analysis.products.top.map(([product, stats]) => 
                    `${product} (${stats.revenue.toLocaleString('ru-RU')} руб)`
                ).join(', ')}\n`;
            }
        }

        if (analysis.financial.avgPrice) {
            result += `\n💰 **ФИНАНСЫ:**\n`;
            result += `• Средняя цена: ${analysis.financial.avgPrice.toLocaleString('ru-RU')} руб\n`;
            result += `• Диапазон цен: ${analysis.financial.minPrice.toLocaleString('ru-RU')} - ${analysis.financial.maxPrice.toLocaleString('ru-RU')} руб\n`;
        }

        // Рекомендации
        result += `\n💡 **РЕКОМЕНДАЦИИ:**\n`;
        
        if (analysis.sales.totalRevenue > 100000) {
            result += `• Отличная выручка! Рассмотрите расширение ассортимента\n`;
        }
        
        if (analysis.customers.top.length > 0) {
            result += `• Сфокусируйтесь на ключевых клиентах\n`;
        }
        
        if (analysis.products.top.length > 0) {
            const topProduct = analysis.products.top[0];
            result += `• Основной доход от "${topProduct[0]}" - развивайте это направление\n`;
        }

        if (analysis.issues.length > 0) {
            result += `\n⚠️ **ПРОБЛЕМЫ:**\n`;
            analysis.issues.forEach(issue => result += `• ${issue}\n`);
        }

        return result;
    }
}

// Запуск бота
new ExcelAIAgent();

// Обработка ошибок
process.on('unhandledRejection', (error) => {
    console.error('❌ Необработанная ошибка:', error);
});