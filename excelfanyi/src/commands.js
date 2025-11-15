/* global Office, Excel */

Office.onReady(() => {
    // 注册功能区按钮事件
});

// 快速翻译选中单元格
async function quickTranslate() {
    try {
        await Excel.run(async (context) => {
            const range = context.workbook.getSelectedRange();
            range.load("values");
            await context.sync();
            
            const values = range.values;
            const translatedValues = [];
            
            for (let i = 0; i < values.length; i++) {
                translatedValues[i] = [];
                for (let j = 0; j < values[i].length; j++) {
                    const cellValue = values[i][j];
                    if (cellValue && typeof cellValue === 'string') {
                        // 这里使用简单的翻译逻辑，实际应该调用翻译API
                        translatedValues[i][j] = `[已翻译] ${cellValue}`;
                    } else {
                        translatedValues[i][j] = cellValue;
                    }
                }
            }
            
            range.values = translatedValues;
            await context.sync();
        });
    } catch (error) {
        console.error(error);
    }
}

// 导出函数供Office调用
if (typeof window !== 'undefined') {
    window.quickTranslate = quickTranslate;
}