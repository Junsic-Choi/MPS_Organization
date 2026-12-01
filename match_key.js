// =====================================================================================
// 기종 매칭 키 (MPS 기종명 ↔ SAP 자재/기종 비교용) - 서버(extractor.js)와 대시보드 화면이 함께 사용
//
// 예전에는 서버와 화면에 각각 다른 버전이 있어서, 화면 쪽은 '/'를 먼저 지우는 바람에
// 'DNM750/50 II' 같은 이름의 전용 규칙이 동작하지 않았습니다(D7552 등 잘못된 키). 이 파일 하나로 통일합니다.
// 규칙을 바꿀 때는 이 파일만 수정하고, 대시보드는 /match_key.js 로 같은 파일을 불러옵니다.
// =====================================================================================
(function (root) {
    function getMatchKey(s) {
        if (!s) return '';
        let n = s.toString().toUpperCase().trim();

        // Boring 기종 특수 보정: DBC130L-II (MPS) <-> DBC13L2 (SAP)
        if (n.replace(/[^A-Z0-9]/g, '').includes('DBC130L')) n = n.replace(/DBC\s*-?\s*130\s*L/, 'DBC13L');

        // [1. CLEANUP & BRAND PROTECTION]
        n = n.replace(/PUMA|LYNX/g, '').replace(/\s+/g, '').trim();
        // Only remove leading P/L if it's NOT LEO
        if (n.startsWith('P') || (n.startsWith('L') && !n.startsWith('LEO'))) {
            n = n.substring(1);
        }

        // [2. ROMAN TO NUMBER]
        n = n.replace(/VIII/g, '8').replace(/VII/g, '7').replace(/VI/g, '6').replace(/IV/g, '4').replace(/IX/g, '9');
        n = n.replace(/III/g, '3').replace(/II/g, '2');

        // [3. SMX SPECIAL]
        if (n.includes('SMX')) {
            n = n.replace(/SMX2(?![0-9])/g, 'SMX21');
            n = n.replace(/2100/g, '21').replace(/3100/g, '31').replace(/5100/g, '51');
            n = n.replace(/SYYB/g, 'SYY').replace(/STB/g, 'SB');
        }

        // [4. PINPOINT MAPPING - SHARED FOR BOTH SIDES] ('/'가 남아 있는 상태에서 판정)
        if (n.includes('DNM750L/50') || n === 'DNM755L') return 'D755L';
        if (n.includes('DNM750/50') || n === 'DNM7550' || n === 'DNM755') return 'D755';
        if (n.includes('ST38GS')) return 'ST38GS2';
        if (n.includes('ST10GS')) return 'ST1GS2';
        if (n.includes('DST20')) return 'DST20';
        if (n.includes('LEO16')) return 'LEO16';

        // VTR/VF Grouping
        if (n.startsWith('VTR')) {
            const m = n.match(/VTR(\d{2})/);
            if (m) return 'VTR' + m[1];
        }
        if (n.startsWith('DVF')) {
            const m = n.match(/DVF(\d)/);
            if (m) return 'DVF' + m[1];
        }
        if (n.startsWith('VCF') || n.startsWith('VF')) {
            const m = n.match(/(?:VCF|VF)(\d)/);
            if (m) return 'VF' + m[1];
        }

        // [5. LEGACY STABLE RULES]
        n = n.replace(/DNM(\d+)0\/(\d+)/, 'DNM$1$2');
        if (n.startsWith('MYNX')) n = 'M' + n.substring(4);
        else if (n.startsWith('VMX')) n = 'M' + n.substring(3);
        else if (n.startsWith('VM')) n = 'V' + n.substring(2);
        else if (n.startsWith('MP')) n = 'M' + n.substring(2);
        else if (n.startsWith('DNM')) n = 'D' + n.substring(3);
        else if (n.startsWith('DBC')) n = 'DB' + n.substring(3);
        else if (n.startsWith('DCM')) n = 'DC' + n.substring(3);
        else if (n.startsWith('DVF')) n = 'V' + n.substring(3);
        else if (n.startsWith('VT') && !n.startsWith('VTR')) n = 'V' + n.substring(2);
        else if (n.startsWith('TT') && !n.startsWith('TTR')) n = 'T' + n.substring(2);

        // [6. FINAL NORMALIZATION]
        let key = n.replace(/[^A-Z1-9]/g, '');
        if (key === 'DST2') key = 'DST20';
        key = key.replace(/0/g, '');

        // Protect L for series like D755L
        if (key === 'D755' && n.includes('L')) {
            return 'D755L';
        }

        key = key.replace(/[A-Z]+$/, '');
        if (key.startsWith('DC')) key = key.replace(/[A-Z]$/, '');

        return key;
    }

    if (typeof module !== 'undefined' && module.exports) {
        module.exports = { getMatchKey };
    }
    if (root) root.getMatchKey = getMatchKey;
})(typeof window !== 'undefined' ? window : null);
