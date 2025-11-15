// 百度翻译API配置
const BAIDU_CONFIG = {
    appId: '20240606002043888',
    secretKey: '7NmA_d4cfbddrn6v3k8ue0fkg',
    apiUrl: 'https://fanyi-api.baidu.com/api/trans/vip/translate'
};

// 百度翻译语言代码映射
const BAIDU_LANG_MAP = {
    'auto': 'auto',
    'zh': 'zh',
    'en': 'en',
    'ja': 'jp',
    'ko': 'kor',
    'fr': 'fra',
    'de': 'de',
    'es': 'spa',
    'ru': 'ru'
};

// 微软翻译API配置（需要用户自行配置）
const MICROSOFT_CONFIG = {
    apiKey: 'YOUR_MICROSOFT_TRANSLATOR_KEY',
    region: 'YOUR_REGION',
    apiUrl: 'https://api.cognitive.microsofttranslator.com/translate'
};

// Google翻译配置
const GOOGLE_CONFIG = {
    apiUrl: 'https://translate.googleapis.com/translate_a/single'
};

// 导出配置
if (typeof module !== 'undefined' && module.exports) {
    module.exports = {
        BAIDU_CONFIG,
        BAIDU_LANG_MAP,
        MICROSOFT_CONFIG,
        GOOGLE_CONFIG
    };
} else if (typeof window !== 'undefined') {
    window.CONFIG = {
        BAIDU_CONFIG,
        BAIDU_LANG_MAP,
        MICROSOFT_CONFIG,
        GOOGLE_CONFIG
    };
}