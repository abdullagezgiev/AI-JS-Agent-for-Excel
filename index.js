const TelegramBot = require('node-telegram-bot-api');
const axios = require('axios');
const ExcelJS = require('exceljs');
require('dotenv').config();

class ExcelAIAgent {
    constructor() {
        this.bot = new TelegramBot(process.env.TELEGRAM_TOKEN, { polling: true });
        this.setupHandlers();
        console.log('🤖 Умный Excel анализатор запущен...');
    }

    setupHandlers() {
        this.bot.onText(/\/start/, (msg) => {
            this.bot.sendMessage(msg.chat.id, 
                `📊 **Умный анализатор Excel** 

Отправьте Excel файл и получите полный бизнес-анализ!`,
                { parse_mode: 'Markdown' }
            );
        });

        this.bot.on('document', async (msg) => {
            const chatId = msg.chat.id;
            const fileId = msg.document.file_id;
            const fileName = msg.document.file_name;

            if (!fileName.match(/\.(xlsx|xls)$/i)) {
                this.bot.sendMessage(chatId, '❌ Пожалуйста, отправьте Excel файл (.xlsx или .xls)');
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
        
        // Улучшенный анализ данных
        const analysis = await this.comprehensiveAnalysis(worksheet, filename);
        
        // AI анализ
        const aiInsights = await this.getAIAnalysis(analysis);
        
        return this.formatAdvancedResult(analysis, aiInsights);
    }

    async comprehensiveAnalysis(worksheet, filename) {
        const data = [];
        const columns = [];
        
        // Собираем заголовки (первая строка)
        const headerRow = worksheet.getRow(1);
        headerRow.eachCell((cell, colNumber) => {
            columns.push(cell.value?.toString() || `Колонка_${colNumber}`);
        });

        console.log('🔍 Найдены колонки:', columns);

        // Собираем данные (со второй строки)
        for (let i = 2; i <= worksheet.rowCount; i++) {
            const row = worksheet.getRow(i);
            const rowData = {};
            let hasData = false;
            
            columns.forEach((col, index) => {
                const cellValue = row.getCell(index + 1).value;
                rowData[col] = cellValue;
                if (cellValue !== null && cellValue !== undefined && cellValue !== '') {
                    hasData = true;
                }
            });
            
            if (hasData) {
                data.push(rowData);
            }
        }

        console.log(`📊 Обработано строк: ${data.length}`);

        // 🔥 УЛУЧШЕННЫЙ АНАЛИЗ ДАННЫХ:
        const analysis = {
            filename,
            forecast: {},
            ltv: {},
            trends: {},
            basic: {
                rows: data.length,
                columns: columns,
                columnCount: columns.length
            },
            financial: this.financialAnalysis(data, columns),
            sales: this.salesAnalysis(data, columns),
            customers: this.customerAnalysis(data, columns),
            products: this.productAnalysis(data, columns),
            issues: this.findIssues(data, columns)
        };

        console.log('📈 Результат анализа:', JSON.stringify(analysis, null, 2));

        // 🔥 ДОБАВЬТЕ ЭТО В КОНЕЦ МЕТОДА:
        const dateCol = columns.find(col => col.toLowerCase().includes('дата'));
        const amountCol = columns.find(col => col.toLowerCase().includes('количеств'));
        const revenueCol = columns.find(col => col.toLowerCase().includes('цена'));
        const customerCol = columns.find(col => col.toLowerCase().includes('клиент'));

        // Прогноз продаж
        if (dateCol && amountCol) {
            analysis.forecast.sales = this.forecastSales(data, dateCol, amountCol);
        }

        // LTV клиентов
        if (customerCol && revenueCol) {
            analysis.ltv.segments = this.calculateLTV(data, customerCol, revenueCol);
        }

        // Тренды
        if (dateCol && amountCol) {
            analysis.trends.sales = this.analyzeTrends(data, dateCol, amountCol);
        }

        return analysis;
    }

    // 💰 ФИНАНСОВЫЙ АНАЛИЗ
    financialAnalysis(data, columns) {
        const financialCols = columns.filter(col => 
            col.toLowerCase().includes('сумм') || 
            col.toLowerCase().includes('цена') ||
            col.toLowerCase().includes('доход') ||
            col.toLowerCase().includes('расход') ||
            col.toLowerCase().includes('прибыль') ||
            col.toLowerCase().includes('цена') ||
            col.toLowerCase().includes('стоимость')
        );

        if (financialCols.length === 0) return null;

        const result = {};
        financialCols.forEach(col => {
            const values = data.map(row => {
                const val = row[col];
                if (typeof val === 'number') return val;
                if (typeof val === 'string') {
                    // Пробуем извлечь числа из строк
                    const num = parseFloat(val.replace(/[^\d.,]/g, '').replace(',', '.'));
                    return isNaN(num) ? null : num;
                }
                return null;
            }).filter(val => val !== null);
            
            if (values.length > 0) {
                result[col] = {
                    total: values.reduce((a, b) => a + b, 0),
                    average: values.reduce((a, b) => a + b, 0) / values.length,
                    min: Math.min(...values),
                    max: Math.max(...values),
                    count: values.length
                };
            }
        });

        return result;
    }

    // 📈 АНАЛИЗ ПРОДАЖ
    salesAnalysis(data, columns) {
        const dateCol = columns.find(col => 
            col.toLowerCase().includes('дата') || 
            col.toLowerCase().includes('date')
        );
        
        const amountCol = columns.find(col => 
            col.toLowerCase().includes('количеств') || 
            col.toLowerCase().includes('amount') ||
            col.toLowerCase().includes('кол-во')
        );

        const priceCol = columns.find(col => 
            col.toLowerCase().includes('цена') || 
            col.toLowerCase().includes('price') ||
            col.toLowerCase().includes('стоимость')
        );

        // РАСЧЕТ ВЫРУЧКИ
        let totalRevenue = 0;
        data.forEach(row => {
            const quantity = parseFloat(row[amountCol]) || 0;
            const price = parseFloat(row[priceCol]) || 0;
            totalRevenue += quantity * price;
        });

        if (!dateCol || !amountCol) return { total: totalRevenue };

        // Группировка по месяцам
        const monthlySales = {};
        data.forEach(row => {
            if (row[dateCol] && row[amountCol]) {
                let date;
                if (row[dateCol] instanceof Date) {
                    date = row[dateCol];
                } else {
                    date = new Date(row[dateCol]);
                }
                
                if (!isNaN(date.getTime())) {
                    const monthKey = `${date.getFullYear()}-${date.getMonth() + 1}`;
                    const quantity = parseFloat(row[amountCol]) || 0;
                    
                    if (!monthlySales[monthKey]) monthlySales[monthKey] = 0;
                    monthlySales[monthKey] += quantity;
                }
            }
        });

        return {
            monthly: monthlySales,
            total: totalRevenue,
            average: Object.values(monthlySales).reduce((a, b) => a + b, 0) / Object.keys(monthlySales).length || 0,
            trend: this.calculateTrend(Object.values(monthlySales))
        };
    }

    // 👥 АНАЛИЗ КЛИЕНТОВ
    customerAnalysis(data, columns) {
        const customerCol = columns.find(col => 
            col.toLowerCase().includes('клиент') || 
            col.toLowerCase().includes('customer') ||
            col.toLowerCase().includes('покупатель') ||
            col.toLowerCase().includes('заказчик')
        );

        if (!customerCol) return null;

        const customerStats = {};
        const customerRevenue = {};
        const priceCol = columns.find(col => col.toLowerCase().includes('цена'));
        const quantityCol = columns.find(col => col.toLowerCase().includes('количеств'));

        data.forEach(row => {
            const customer = row[customerCol];
            if (customer) {
                if (!customerStats[customer]) {
                    customerStats[customer] = 0;
                    customerRevenue[customer] = 0;
                }
                customerStats[customer]++;
                
                // Считаем выручку по клиенту
                const quantity = parseFloat(row[quantityCol]) || 0;
                const price = parseFloat(row[priceCol]) || 0;
                customerRevenue[customer] += quantity * price;
            }
        });

        return {
            totalCustomers: Object.keys(customerStats).length,
            topCustomers: Object.entries(customerStats)
                .sort((a, b) => b[1] - a[1])
                .slice(0, 5),
            topRevenue: Object.entries(customerRevenue)
                .sort((a, b) => b[1] - a[1])
                .slice(0, 3),
            totalRevenue: Object.values(customerRevenue).reduce((a, b) => a + b, 0)
        };
    }

    // 📦 ABC-АНАЛИЗ ТОВАРОВ
    productAnalysis(data, columns) {
        const productCol = columns.find(col => 
            col.toLowerCase().includes('товар') || 
            col.toLowerCase().includes('product') ||
            col.toLowerCase().includes('наименован') ||
            col.toLowerCase().includes('продукт')
        );

        const priceCol = columns.find(col => 
            col.toLowerCase().includes('цена') || 
            col.toLowerCase().includes('price')
        );

        const quantityCol = columns.find(col => 
            col.toLowerCase().includes('количеств') || 
            col.toLowerCase().includes('quantity')
        );

        if (!productCol) return null;

        const productRevenue = {};
        const productQuantity = {};
        
        data.forEach(row => {
            const product = row[productCol];
            const quantity = parseFloat(row[quantityCol]) || 0;
            const price = parseFloat(row[priceCol]) || 0;
            const revenue = quantity * price;
            
            if (product) {
                if (!productRevenue[product]) {
                    productRevenue[product] = 0;
                    productQuantity[product] = 0;
                }
                productRevenue[product] += revenue;
                productQuantity[product] += quantity;
            }
        });

        const totalRevenue = Object.values(productRevenue).reduce((a, b) => a + b, 0);
        const products = Object.entries(productRevenue)
            .sort((a, b) => b[1] - a[1])
            .map(([product, revenue], index) => ({
                product,
                revenue,
                quantity: productQuantity[product],
                share: totalRevenue > 0 ? (revenue / totalRevenue) * 100 : 0,
                category: this.getABCCategory(index, Object.keys(productRevenue).length)
            }));

        return {
            totalRevenue,
            totalQuantity: Object.values(productQuantity).reduce((a, b) => a + b, 0),
            topProducts: products.slice(0, 5),
            abcAnalysis: products
        };
    }

    getABCCategory(index, totalProducts) {
        if (totalProducts === 0) return 'N/A';
        if (index < totalProducts * 0.2) return 'A';
        if (index < totalProducts * 0.5) return 'B';
        return 'C';
    }

    // ⚠️ ВЫЯВЛЕНИЕ ПРОБЛЕМ
    findIssues(data, columns) {
        const issues = [];

        // Проверка на пропущенные значения (только реальные пропуски)
        columns.forEach(col => {
            const missingCount = data.filter(row => 
                row[col] === null || row[col] === undefined || row[col] === ''
            ).length;
            
            if (missingCount > 0 && missingCount < data.length) {
                issues.push(`В колонке "${col}" ${missingCount} пропущенных значений (${((missingCount/data.length)*100).toFixed(1)}%)`);
            }
        });

        // Проверка на нулевые цены или количества
        const priceCol = columns.find(col => col.toLowerCase().includes('цена'));
        const quantityCol = columns.find(col => col.toLowerCase().includes('количеств'));
        
        if (priceCol) {
            const zeroPrices = data.filter(row => {
                const price = parseFloat(row[priceCol]) || 0;
                return price === 0;
            }).length;
            if (zeroPrices > 0) issues.push(`Найдено ${zeroPrices} товаров с нулевой ценой`);
        }

        return issues;
    }

    calculateTrend(values) {
        if (values.length < 2) return 'недостаточно данных';
        const first = values[0];
        const last = values[values.length - 1];
        const change = ((last - first) / first) * 100;
        
        if (change > 10) return '📈 сильный рост';
        if (change > 0) return '↗️ умеренный рост';
        if (change > -10) return '↘️ умеренное падение';
        return '📉 сильное падение';
    }

    async getAIAnalysis(analysis) {
        try {
            // Если нет OpenAI ключа, используем улучшенный fallback
            if (!process.env.OPENAI_API_KEY) {
                return this.getEnhancedFallbackAnalysis(analysis);
            }

            const prompt = this.createAIPrompt(analysis);
            
            const headers = {
                'Authorization': `Bearer ${process.env.OPENAI_API_KEY}`,
                'Content-Type': 'application/json'
            };

            const data = {
                model: 'gpt-3.5-turbo',
                messages: [{ role: 'user', content: prompt }],
                max_tokens: 1500
            };

            const response = await axios.post(
                'https://api.openai.com/v1/chat/completions',
                data, 
                { headers, timeout: 30000 }
            );
            
            return response.data.choices[0].message.content;
            
        } catch (error) {
            console.error('AI Analysis Error:', error.message);
            return this.getEnhancedFallbackAnalysis(analysis);
        }
    }

    getEnhancedFallbackAnalysis(analysis) {
        let insights = "## 🎯 КЛЮЧЕВЫЕ ВЫВОДЫ\n\n";
        
        if (analysis.financial) {
            insights += "💰 **ФИНАНСОВЫЕ ПОКАЗАТЕЛИ:**\n";
            Object.entries(analysis.financial).forEach(([col, stats]) => {
                insights += `• ${col}: общая сумма ${stats.total.toLocaleString('ru-RU')}, среднее ${stats.average.toLocaleString('ru-RU')}\n`;
            });
        }

        if (analysis.sales && analysis.sales.total > 0) {
            insights += `\n📈 **ОБЩАЯ ВЫРУЧКА:** ${analysis.sales.total.toLocaleString('ru-RU')} руб\n`;
        }

        if (analysis.customers) {
            insights += `\n👥 **КЛИЕНТЫ:** ${analysis.customers.totalCustomers} уникальных клиентов\n`;
            if (analysis.customers.topRevenue && analysis.customers.topRevenue.length > 0) {
                insights += `• Топ по выручке: ${analysis.customers.topRevenue.map(([name, rev]) => `${name} (${rev.toLocaleString('ru-RU')} руб)`).join(', ')}\n`;
            }
        }

        if (analysis.products) {
            insights += `\n📦 **ТОВАРЫ:** общая выручка ${analysis.products.totalRevenue.toLocaleString('ru-RU')} руб\n`;
            if (analysis.products.topProducts && analysis.products.topProducts.length > 0) {
                insights += `• Топ товары: ${analysis.products.topProducts.map(p => `${p.product} (${p.revenue.toLocaleString('ru-RU')} руб)`).join(', ')}\n`;
            }
        }

        insights += "\n💡 **РЕКОМЕНДАЦИИ:**\n";
        
        if (analysis.products && analysis.products.abcAnalysis) {
            const aProducts = analysis.products.abcAnalysis.filter(p => p.category === 'A');
            if (aProducts.length > 0) {
                insights += `• Сфокусируйтесь на товарах категории A: ${aProducts.map(p => p.product).join(', ')}\n`;
            }
        }

        if (analysis.customers && analysis.customers.topRevenue) {
            insights += `• Развивайте отношения с ключевыми клиентами: ${analysis.customers.topRevenue.slice(0, 2).map(([name]) => name).join(', ')}\n`;
        }

        if (analysis.sales && analysis.sales.total > 100000) {
            insights += `• Отличные показатели! Рассмотрите расширение ассортимента\n`;
        }

        return insights;
    }

    createAIPrompt(analysis) {
        return `
Проанализируй эти бизнес-данные и дай конкретные практические рекомендации:

ОСНОВНАЯ ИНФОРМАЦИЯ:
- Файл: ${analysis.filename}
- Строк данных: ${analysis.basic.rows}
- Колонки: ${analysis.basic.columns.join(', ')}

${analysis.financial ? `ФИНАНСОВЫЕ ДАННЫЕ: ${JSON.stringify(analysis.financial, null, 2)}` : ''}
${analysis.sales ? `ДАННЫЕ ПРОДАЖ: ${JSON.stringify(analysis.sales, null, 2)}` : ''}
${analysis.customers ? `ДАННЫЕ КЛИЕНТОВ: ${JSON.stringify(analysis.customers, null, 2)}` : ''}
${analysis.products ? `ДАННЫЕ ТОВАРОВ: ${JSON.stringify(analysis.products, null, 2)}` : ''}
${analysis.issues ? `ПРОБЛЕМЫ: ${analysis.issues.join(', ')}` : ''}

Дай развернутый анализ в формате:

🎯 КЛЮЧЕВЫЕ ВЫВОДЫ
- Главные инсайты из данных

💰 ФИНАНСОВАЯ ОПТИМИЗАЦИЯ  
- Конкретные рекомендации по ценам и выручке

📈 РОСТ ПРОДАЖ
- Как увеличить выручку на основе данных

👥 УЛУЧШЕНИЕ КЛИЕНТСКОГО ОПЫТА
- Рекомендации по клиентам

⚠️ РИСКИ И ВОЗМОЖНОСТИ
- На что обратить внимание

Будь максимально конкретным и практичным! Используй числа из данных.
`;
    }

    formatAdvancedResult(analysis, aiInsights) {
        let result = `📊 **ПОЛНЫЙ АНАЛИЗ: ${analysis.filename}**\n\n`;
        
        result += `📈 **Основная статистика:**\n`;
        result += `• Строк данных: ${analysis.basic.rows}\n`;
        result += `• Колонок: ${analysis.basic.columnCount}\n`;
        
        if (analysis.sales && analysis.sales.total > 0) {
            result += `• Общая выручка: ${analysis.sales.total.toLocaleString('ru-RU')} руб\n`;
        }
        
        if (analysis.customers) {
            result += `• Уникальных клиентов: ${analysis.customers.totalCustomers}\n`;
        }

        if (analysis.products) {
            result += `• Уникальных товаров: ${analysis.products.abcAnalysis.length}\n`;
        }

        result += `\n🔍 **AI-АНАЛИЗ И РЕКОМЕНДАЦИИ:**\n${aiInsights}\n`;

        if (analysis.issues && analysis.issues.length > 0) {
            result += `\n⚠️ **ОБНАРУЖЕННЫЕ ПРОБЛЕМЫ:**\n`;
            analysis.issues.forEach(issue => result += `• ${issue}\n`);
        }

        result += `\n💡 *Для более детального анализа отправьте уточняющий вопрос*`;

        // 🔥 ДОБАВЬТЕ ЭТИ РАЗДЕЛЫ:
    
        // ПРОГНОЗ
        if (analysis.forecast.sales) {
            result += `\n🔮 **ПРОГНОЗ:**\n`;
            result += `• Следующий месяц: ${analysis.forecast.sales.forecastValue.toLocaleString('ru-RU')} руб\n`;
            result += `• Рост: ${analysis.forecast.sales.growth}%\n`;
            result += `• Уверенность: ${analysis.forecast.sales.confidence}%\n`;
        }

        // LTV
        if (analysis.ltv.segments) {
            result += `\n👑 **ЦЕННОСТЬ КЛИЕНТОВ:**\n`;
            if (analysis.ltv.segments.vip.count > 0) {
                result += `• VIP: ${analysis.ltv.segments.vip.count} клиентов\n`;
            }
            if (analysis.ltv.segments.loyal.count > 0) {
                result += `• Лояльные: ${analysis.ltv.segments.loyal.count} клиентов\n`;
            }
        }

        // ТРЕНДЫ
        if (analysis.trends.sales) {
            result += `\n📈 **ТРЕНДЫ:**\n`;
            analysis.trends.sales.forEach(trend => result += `• ${trend}\n`);
        }

        result += `\n🔍 **AI-АНАЛИЗ:**\n${aiInsights}\n`;
        return result;
    }

    // Добавьте в класс ExcelAIAgent:

    forecastSales(data, dateColumn, amountColumn) {
        if (!dateColumn || !amountColumn) return null;
        
        // Группировка по месяцам
        const monthlyData = {};
        data.forEach(row => {
            const date = new Date(row[dateColumn]);
            if (!isNaN(date.getTime())) {
                const monthKey = `${date.getFullYear()}-${date.getMonth() + 1}`;
                const amount = this.parseNumber(row[amountColumn]) || 0;
                
                if (!monthlyData[monthKey]) monthlyData[monthKey] = 0;
                monthlyData[monthKey] += amount;
            }
        });

        // Преобразуем в массив для анализа
        const months = Object.keys(monthlyData).sort();
        const values = months.map(month => monthlyData[month]);
        
        if (values.length < 3) return null;

        // Простой линейный прогноз
        const forecast = this.calculateLinearForecast(values);
        const nextMonth = this.getNextMonth(months[months.length - 1]);
        
        return {
            nextMonth: nextMonth,
            forecastValue: forecast,
            confidence: this.calculateConfidence(values),
            trend: this.analyzeTrend(values),
            growth: ((forecast - values[values.length - 1]) / values[values.length - 1]) * 100
        };
    }

    calculateLinearForecast(values) {
        const n = values.length;
        let sumX = 0, sumY = 0, sumXY = 0, sumX2 = 0;
        
        for (let i = 0; i < n; i++) {
            sumX += i;
            sumY += values[i];
            sumXY += i * values[i];
            sumX2 += i * i;
        }
        
        const slope = (n * sumXY - sumX * sumY) / (n * sumX2 - sumX * sumX);
        const intercept = (sumY - slope * sumX) / n;
        
        return Math.max(0, intercept + slope * n); // Прогноз на следующий период
    }

    getNextMonth(lastMonth) {
        const [year, month] = lastMonth.split('-').map(Number);
        return month === 12 ? `${year + 1}-1` : `${year}-${month + 1}`;
    }

    calculateConfidence(values) {
        // Простая оценка уверенности на основе стабильности данных
        const avg = values.reduce((a, b) => a + b, 0) / values.length;
        const variance = values.reduce((sum, val) => sum + Math.pow(val - avg, 2), 0) / values.length;
        const stability = 1 - (Math.sqrt(variance) / avg);
        
        return Math.max(0.3, Math.min(0.9, stability)); // От 30% до 90% уверенности
    }

    // РАСЧЕТ LTV КЛИЕНТОВ
    // Добавьте в класс:

    calculateLTV(data, customerColumn, revenueColumn, dateColumn) {
        if (!customerColumn || !revenueColumn || !dateColumn) return null;
        
        const customerData = {};
        
        // Собираем данные по клиентам
        data.forEach(row => {
            const customer = row[customerColumn];
            const revenue = this.parseNumber(row[revenueColumn]) || 0;
            const date = new Date(row[dateColumn]);
            
            if (customer && !isNaN(date.getTime())) {
                if (!customerData[customer]) {
                    customerData[customer] = {
                        totalRevenue: 0,
                        firstPurchase: date,
                        lastPurchase: date,
                        purchases: 0
                    };
                }
                
                customerData[customer].totalRevenue += revenue;
                customerData[customer].purchases++;
                customerData[customer].lastPurchase = new Date(Math.max(
                    customerData[customer].lastPurchase.getTime(), 
                    date.getTime()
                ));
            }
        });

        // Рассчитываем LTV для каждого клиента
        const ltvAnalysis = {};
        const now = new Date();
        
        Object.entries(customerData).forEach(([customer, data]) => {
            const lifespan = (data.lastPurchase - data.firstPurchase) / (1000 * 60 * 60 * 24 * 30); // в месяцах
            const avgOrderValue = data.totalRevenue / data.purchases;
            const purchaseFrequency = data.purchases / Math.max(1, lifespan);
            
            ltvAnalysis[customer] = {
                ltv: data.totalRevenue,
                lifespan: Math.round(lifespan * 10) / 10,
                avgOrderValue: Math.round(avgOrderValue),
                purchaseFrequency: Math.round(purchaseFrequency * 100) / 100,
                customerType: this.classifyCustomer(data.totalRevenue, lifespan)
            };
        });

        return ltvAnalysis;
    }

    classifyCustomer(ltv, lifespan) {
        if (ltv > 100000 && lifespan > 6) return 'VIP';
        if (ltv > 50000 && lifespan > 3) return 'Лояльный';
        if (ltv > 10000) return 'Перспективный';
        if (ltv > 0) return 'Новый';
        return 'Неактивный';
    }

    analyzeCustomerSegments(ltvData) {
        const segments = {
            vip: { count: 0, totalLTV: 0, avgLTV: 0 },
            loyal: { count: 0, totalLTV: 0, avgLTV: 0 },
            promising: { count: 0, totalLTV: 0, avgLTV: 0 },
            new: { count: 0, totalLTV: 0, avgLTV: 0 }
        };
        
        Object.values(ltvData).forEach(customer => {
            const segment = segments[customer.customerType?.toLowerCase()] || segments.new;
            segment.count++;
            segment.totalLTV += customer.ltv;
        });
        
        // Рассчитываем средние значения
        Object.keys(segments).forEach(segment => {
            if (segments[segment].count > 0) {
                segments[segment].avgLTV = segments[segment].totalLTV / segments[segment].count;
            }
        });
        
        return segments;
    }

    // ВЫЯВЛЕНИЕ ТРЕНДОВ И АНОМАЛИЙ
    // Добавьте в класс:

    detectTrendsAndAnomalies(data, dateColumn, valueColumn) {
        if (!dateColumn || !valueColumn) return null;
        
        // Группировка по датам
        const dailyData = {};
        data.forEach(row => {
            const date = new Date(row[dateColumn]);
            if (!isNaN(date.getTime())) {
                const dateKey = date.toISOString().split('T')[0];
                const value = this.parseNumber(row[valueColumn]) || 0;
                
                if (!dailyData[dateKey]) dailyData[dateKey] = 0;
                dailyData[dateKey] += value;
            }
        });

        const dates = Object.keys(dailyData).sort();
        const values = dates.map(date => dailyData[date]);
        
        return {
            trends: this.analyzeAdvancedTrends(values, dates),
            anomalies: this.detectAnomalies(values, dates),
            seasonality: this.detectSeasonality(values),
            volatility: this.calculateVolatility(values)
        };
    }

    analyzeAdvancedTrends(values, dates) {
        if (values.length < 7) return null;
        
        const trends = [];
        
        // Тренд за последнюю неделю
        const lastWeek = values.slice(-7);
        const weekTrend = this.calculateTrend(lastWeek);
        
        // Тренд за последний месяц
        const lastMonth = values.slice(-30);
        const monthTrend = lastMonth.length >= 7 ? this.calculateTrend(lastMonth) : 'недостаточно данных';
        
        // Сравнение с предыдущим периодом
        if (values.length >= 14) {
            const currentPeriod = values.slice(-7);
            const previousPeriod = values.slice(-14, -7);
            const growth = this.calculateGrowth(currentPeriod, previousPeriod);
            trends.push(`Рост за неделю: ${growth}%`);
        }
        
        trends.push(`Тренд за неделю: ${weekTrend}`);
        if (monthTrend !== 'недостаточно данных') {
            trends.push(`Тренд за месяц: ${monthTrend}`);
        }
        
        return trends;
    }

    detectAnomalies(values, dates) {
        if (values.length < 5) return [];
        
        const anomalies = [];
        const avg = values.reduce((a, b) => a + b, 0) / values.length;
        const std = Math.sqrt(values.reduce((sum, val) => sum + Math.pow(val - avg, 2), 0) / values.length);
        
        values.forEach((value, index) => {
            if (Math.abs(value - avg) > 2 * std) {
                anomalies.push({
                    date: dates[index],
                    value: value,
                    deviation: ((value - avg) / avg * 100).toFixed(1) + '%',
                    type: value > avg ? 'ПИК' : 'ПАДЕНИЕ'
                });
            }
        });
        
        return anomalies.slice(0, 5); // Возвращаем топ-5 аномалий
    }

    detectSeasonality(values) {
        if (values.length < 30) return 'недостаточно данных для анализа сезонности';
        
        // Простой анализ дней недели (если бы были daily данные)
        const patterns = [];
        
        // Анализ роста/падения
        const increasing = values.filter((val, i, arr) => i > 0 && val > arr[i-1]).length;
        const decreasing = values.filter((val, i, arr) => i > 0 && val < arr[i-1]).length;
        
        if (increasing > decreasing * 1.5) patterns.push('📈 Преобладает рост');
        if (decreasing > increasing * 1.5) patterns.push('📉 Преобладает снижение');
        
        return patterns.length > 0 ? patterns : 'Стабильные показатели';
    }

    calculateVolatility(values) {
        const returns = [];
        for (let i = 1; i < values.length; i++) {
            if (values[i-1] > 0) {
                returns.push((values[i] - values[i-1]) / values[i-1]);
            }
        }
        
        const avgReturn = returns.reduce((a, b) => a + b, 0) / returns.length;
        const variance = returns.reduce((sum, ret) => sum + Math.pow(ret - avgReturn, 2), 0) / returns.length;
        
        return Math.sqrt(variance) * 100; // Волатильность в %
    }

    calculateGrowth(current, previous) {
        const currentSum = current.reduce((a, b) => a + b, 0);
        const previousSum = previous.reduce((a, b) => a + b, 0);
        return previousSum > 0 ? ((currentSum - previousSum) / previousSum * 100).toFixed(1) : '∞';
    }



    // 🔮 ПРОГНОЗ ПРОДАЖ
    forecastSales(data, dateColumn, amountColumn) {
        if (!dateColumn || !amountColumn) return null;
        
        const monthlyData = {};
        data.forEach(row => {
            const date = new Date(row[dateColumn]);
            if (!isNaN(date.getTime())) {
                const monthKey = `${date.getFullYear()}-${date.getMonth() + 1}`;
                const amount = this.parseNumber(row[amountColumn]) || 0;
                
                if (!monthlyData[monthKey]) monthlyData[monthKey] = 0;
                monthlyData[monthKey] += amount;
            }
        });

        const months = Object.keys(monthlyData).sort();
        const values = months.map(month => monthlyData[month]);
        
        if (values.length < 2) return null;

        // Простой прогноз: среднее последних 3 месяцев
        const lastValues = values.slice(-3);
        const forecast = lastValues.reduce((a, b) => a + b, 0) / lastValues.length;
        const lastMonth = months[months.length - 1];
        const nextMonth = this.getNextMonth(lastMonth);
        
        return {
            nextMonth: nextMonth,
            forecastValue: Math.round(forecast),
            confidence: Math.min(80, values.length * 10), // Простая уверенность
            growth: values.length > 1 ? ((forecast - values[values.length - 1]) / values[values.length - 1] * 100).toFixed(1) : 0
        };
    }

    getNextMonth(lastMonth) {
        const [year, month] = lastMonth.split('-').map(Number);
        return month === 12 ? `${year + 1}-1` : `${year}-${month + 1}`;
    }

    // 👑 LTV КЛИЕНТОВ
    calculateLTV(data, customerColumn, revenueColumn) {
        if (!customerColumn || !revenueColumn) return null;
        
        const customerRevenue = {};
        data.forEach(row => {
            const customer = row[customerColumn];
            const revenue = this.parseNumber(row[revenueColumn]) || 0;
            if (customer) {
                if (!customerRevenue[customer]) customerRevenue[customer] = 0;
                customerRevenue[customer] += revenue;
            }
        });

        const segments = {
            vip: { count: 0, totalLTV: 0, avgLTV: 0 },
            loyal: { count: 0, totalLTV: 0, avgLTV: 0 },
            promising: { count: 0, totalLTV: 0, avgLTV: 0 },
            new: { count: 0, totalLTV: 0, avgLTV: 0 }
        };

        Object.values(customerRevenue).forEach(ltv => {
            let segment;
            if (ltv > 100000) segment = 'vip';
            else if (ltv > 50000) segment = 'loyal';
            else if (ltv > 10000) segment = 'promising';
            else segment = 'new';
            
            segments[segment].count++;
            segments[segment].totalLTV += ltv;
        });

        // Средние значения
        Object.keys(segments).forEach(segment => {
            if (segments[segment].count > 0) {
                segments[segment].avgLTV = Math.round(segments[segment].totalLTV / segments[segment].count);
            }
        });

        return segments;
    }

    // 📊 ТРЕНДЫ
    analyzeTrends(data, dateColumn, valueColumn) {
        if (!dateColumn || !valueColumn) return null;
        
        const monthlyData = {};
        data.forEach(row => {
            const date = new Date(row[dateColumn]);
            if (!isNaN(date.getTime())) {
                const monthKey = `${date.getFullYear()}-${date.getMonth() + 1}`;
                const value = this.parseNumber(row[valueColumn]) || 0;
                
                if (!monthlyData[monthKey]) monthlyData[monthKey] = 0;
                monthlyData[monthKey] += value;
            }
        });

        const values = Object.values(monthlyData);
        if (values.length < 2) return null;

        const trends = [];
        const lastValue = values[values.length - 1];
        const prevValue = values[values.length - 2];
        
        if (lastValue > prevValue * 1.2) trends.push('📈 Сильный рост');
        else if (lastValue > prevValue) trends.push('↗️ Умеренный рост');
        else if (lastValue < prevValue) trends.push('↘️ Снижение');
        else trends.push('➡️ Стабильность');

        // Простой анализ волатильности
        const avg = values.reduce((a, b) => a + b, 0) / values.length;
        const max = Math.max(...values);
        const volatility = ((max - avg) / avg * 100).toFixed(1);
        
        if (volatility > 50) trends.push('⚡ Высокая волатильность');
        else if (volatility > 20) trends.push('🌀 Умеренная волатильность');

        return trends;
    }
}

new ExcelAIAgent();