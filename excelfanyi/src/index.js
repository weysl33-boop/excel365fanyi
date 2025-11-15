/* global console, Office, Excel, Vue, ElementUI */

Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        document.getElementById("app").style.display = "block";
    }
});

// Vue应用
new Vue({
    el: '#app',
    data() {
        return {
            translating: false,
            translateSettings: {
                fromLang: 'auto',
                toLang: 'en',
                engine: 'google'
            },
            translateHistory: []
        }
    },
    methods: {
        // 翻译选中的单元格
        async translateSelectedCells() {
            try {
                this.translating = true;
                await Excel.run(async (context) => {
                    const range = context.workbook.getSelectedRange();
                    range.load("values, rowCount, columnCount");
                    await context.sync();
                    
                    const values = range.values;
                    const translatedValues = [];
                    
                    for (let i = 0; i < values.length; i++) {
                        translatedValues[i] = [];
                        for (let j = 0; j < values[i].length; j++) {
                            const cellValue = values[i][j];
                            if (cellValue && typeof cellValue === 'string') {
                                const translated = await this.translateText(cellValue);
                                translatedValues[i][j] = translated;
                                this.addToHistory('单元格翻译', cellValue, translated);
                            } else {
                                translatedValues[i][j] = cellValue;
                            }
                        }
                    }
                    
                    range.values = translatedValues;
                    await context.sync();
                    
                    this.$message.success('选中单元格翻译完成！');
                });
            } catch (error) {
                console.error(error);
                this.$message.error('翻译失败：' + error.message);
            } finally {
                this.translating = false;
            }
        },
        
        // 翻译整个工作表
        async translateWorksheet() {
            try {
                this.translating = true;
                await Excel.run(async (context) => {
                    const worksheet = context.workbook.worksheets.getActiveWorksheet();
                    const usedRange = worksheet.getUsedRange();
                    usedRange.load("values, rowCount, columnCount");
                    await context.sync();
                    
                    const values = usedRange.values;
                    const translatedValues = [];
                    
                    for (let i = 0; i < values.length; i++) {
                        translatedValues[i] = [];
                        for (let j = 0; j < values[i].length; j++) {
                            const cellValue = values[i][j];
                            if (cellValue && typeof cellValue === 'string') {
                                const translated = await this.translateText(cellValue);
                                translatedValues[i][j] = translated;
                                if (i < 5) { // 只记录前5条到历史
                                    this.addToHistory('工作表翻译', cellValue, translated);
                                }
                            } else {
                                translatedValues[i][j] = cellValue;
                            }
                        }
                    }
                    
                    usedRange.values = translatedValues;
                    await context.sync();
                    
                    this.$message.success('工作表翻译完成！');
                });
            } catch (error) {
                console.error(error);
                this.$message.error('翻译失败：' + error.message);
            } finally {
                this.translating = false;
            }
        },
        
        // 翻译整个工作簿
        async translateWorkbook() {
            try {
                this.translating = true;
                await Excel.run(async (context) => {
                    const worksheets = context.workbook.worksheets;
                    worksheets.load("items");
                    await context.sync();
                    
                    for (let i = 0; i < worksheets.items.length; i++) {
                        const worksheet = worksheets.items[i];
                        const usedRange = worksheet.getUsedRange();
                        usedRange.load("values");
                        await context.sync();
                        
                        const values = usedRange.values;
                        const translatedValues = [];
                        
                        for (let row = 0; row < values.length; row++) {
                            translatedValues[row] = [];
                            for (let col = 0; col < values[row].length; col++) {
                                const cellValue = values[row][col];
                                if (cellValue && typeof cellValue === 'string') {
                                    const translated = await this.translateText(cellValue);
                                    translatedValues[row][col] = translated;
                                } else {
                                    translatedValues[row][col] = cellValue;
                                }
                            }
                        }
                        
                        usedRange.values = translatedValues;
                        await context.sync();
                    }
                    
                    this.$message.success('整个工作簿翻译完成！');
                });
            } catch (error) {
                console.error(error);
                this.$message.error('翻译失败：' + error.message);
            } finally {
                this.translating = false;
            }
        },
        
        // 翻译图表标题
        async translateChartTitles() {
            try {
                this.translating = true;
                await Excel.run(async (context) => {
                    const worksheet = context.workbook.worksheets.getActiveWorksheet();
                    const charts = worksheet.charts;
                    charts.load("items");
                    await context.sync();
                    
                    for (let i = 0; i < charts.items.length; i++) {
                        const chart = charts.items[i];
                        chart.title.load("text");
                        await context.sync();
                        
                        if (chart.title.text) {
                            const translated = await this.translateText(chart.title.text);
                            chart.title.text = translated;
                            this.addToHistory('图表标题', chart.title.text, translated);
                        }
                        
                        // 翻译坐标轴标题
                        const axes = chart.axes;
                        axes.load("categoryAxis, valueAxis");
                        await context.sync();
                        
                        if (axes.categoryAxis && axes.categoryAxis.title) {
                            axes.categoryAxis.title.load("text");
                            await context.sync();
                            if (axes.categoryAxis.title.text) {
                                const translated = await this.translateText(axes.categoryAxis.title.text);
                                axes.categoryAxis.title.text = translated;
                            }
                        }
                        
                        if (axes.valueAxis && axes.valueAxis.title) {
                            axes.valueAxis.title.load("text");
                            await context.sync();
                            if (axes.valueAxis.title.text) {
                                const translated = await this.translateText(axes.valueAxis.title.text);
                                axes.valueAxis.title.text = translated;
                            }
                        }
                    }
                    
                    await context.sync();
                    this.$message.success('图表标题翻译完成！');
                });
            } catch (error) {
                console.error(error);
                this.$message.error('翻译失败：' + error.message);
            } finally {
                this.translating = false;
            }
        },
        
        // 翻译工作表名称
        async translateSheetNames() {
            try {
                this.translating = true;
                await Excel.run(async (context) => {
                    const worksheets = context.workbook.worksheets;
                    worksheets.load("items");
                    await context.sync();
                    
                    for (let i = 0; i < worksheets.items.length; i++) {
                        const worksheet = worksheets.items[i];
                        worksheet.load("name");
                        await context.sync();
                        
                        if (worksheet.name) {
                            const translated = await this.translateText(worksheet.name);
                            worksheet.name = translated;
                            this.addToHistory('工作表名称', worksheet.name, translated);
                        }
                    }
                    
                    await context.sync();
                    this.$message.success('工作表名称翻译完成！');
                });
            } catch (error) {
                console.error(error);
                this.$message.error('翻译失败：' + error.message);
            } finally {
                this.translating = false;
            }
        },
        
        // 翻译文本的核心方法
        async translateText(text) {
            if (!text || typeof text !== 'string') return text;
            
            try {
                let translated;
                switch (this.translateSettings.engine) {
                    case 'google':
                        translated = await this.translateWithGoogle(text);
                        break;
                    case 'microsoft':
                        translated = await this.translateWithMicrosoft(text);
                        break;
                    case 'baidu':
                        translated = await this.translateWithBaidu(text);
                        break;
                    default:
                        translated = await this.translateWithGoogle(text);
                }
                return translated;
            } catch (error) {
                console.error('翻译错误:', error);
                return text; // 翻译失败时返回原文
            }
        },
        
        // Google翻译API
        async translateWithGoogle(text) {
            // 注意：实际使用时需要配置API密钥
            const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=${this.translateSettings.fromLang}&tl=${this.translateSettings.toLang}&dt=t&q=${encodeURIComponent(text)}`;
            
            const response = await fetch(url);
            const data = await response.json();
            
            if (data && data[0] && data[0][0] && data[0][0][0]) {
                return data[0][0][0];
            }
            return text;
        },
        
        // 微软翻译API
        async translateWithMicrosoft(text) {
            // 注意：实际使用时需要配置API密钥
            const apiKey = 'YOUR_MICROSOFT_TRANSLATOR_KEY';
            const region = 'YOUR_REGION';
            
            const url = `https://api.cognitive.microsofttranslator.com/translate?api-version=3.0&from=${this.translateSettings.fromLang}&to=${this.translateSettings.toLang}`;
            
            const response = await fetch(url, {
                method: 'POST',
                headers: {
                    'Ocp-Apim-Subscription-Key': apiKey,
                    'Ocp-Apim-Subscription-Region': region,
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify([{ text: text }])
            });
            
            const data = await response.json();
            if (data && data[0] && data[0].translations && data[0].translations[0]) {
                return data[0].translations[0].text;
            }
            return text;
        },
        
        // 百度翻译API
        async translateWithBaidu(text) {
            // 注意：实际使用时需要配置API密钥
            const appId = 'YOUR_BAIDU_APP_ID';
            const secretKey = 'YOUR_BAIDU_SECRET_KEY';
            const salt = Date.now().toString();
            const sign = this.md5(appId + text + salt + secretKey);
            
            const url = `https://fanyi-api.baidu.com/api/trans/vip/translate?q=${encodeURIComponent(text)}&from=${this.translateSettings.fromLang}&to=${this.translateSettings.toLang}&appid=${appId}&salt=${salt}&sign=${sign}`;
            
            const response = await fetch(url);
            const data = await response.json();
            
            if (data && data.trans_result && data.trans_result[0]) {
                return data.trans_result[0].dst;
            }
            return text;
        },
        
        // 简单的MD5实现（用于百度翻译）
        md5(string) {
            // 这里应该使用完整的MD5库，这里只是示例
            return 'simple_hash_' + string.length;
        },
        
        // 添加到翻译历史
        addToHistory(type, fromText, toText) {
            this.translateHistory.unshift({
                type: type,
                fromText: fromText.substring(0, 50) + (fromText.length > 50 ? '...' : ''),
                toText: toText.substring(0, 50) + (toText.length > 50 ? '...' : ''),
                time: new Date().toLocaleTimeString()
            });
            
            // 限制历史记录数量
            if (this.translateHistory.length > 10) {
                this.translateHistory.pop();
            }
        },
        
        // 清空历史记录
        clearHistory() {
            this.translateHistory = [];
            this.$message.success('历史记录已清空');
        }
    }
});