/**
 * Delay Codes Dictionary Loader
 * delay_codes.json dosyasını yükler ve global olarak kullanıma sunar
 */

let delayCodesDict = null;

/**
 * Delay codes JSON dosyasını yükle
 */
export async function loadDelayCodes() {
    if (delayCodesDict) {
        return delayCodesDict;
    }

    try {
        const response = await fetch('delay_codes.json');
        if (!response.ok) {
            throw new Error(`HTTP error! status: ${response.status}`);
        }
        delayCodesDict = await response.json();
        console.log(`✅ ${Object.keys(delayCodesDict).length} gecikme kodu yüklendi`);
        return delayCodesDict;
    } catch (error) {
        console.error('❌ Delay codes yüklenemedi:', error);
        delayCodesDict = {}; // Fallback: boş object
        return delayCodesDict;
    }
}

/**
 * Gecikme kodunun açıklamasını getir
 */
export function getDelayDescription(code) {
    if (!delayCodesDict) {
        console.warn('⚠️ Delay codes henüz yüklenmedi!');
        return `Açıklama bulunamadı (Kod: ${code})`;
    }

    return delayCodesDict[code] || `Açıklama bulunamadı (Kod: ${code})`;
}

/**
 * Tüm delay codes dictionary'sini getir
 */
export function getDelayCodesDict() {
    return delayCodesDict || {};
}
