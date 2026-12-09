// Pure calculation engine and rounding utilities (shared between browser and Node tests)

export function roundHalfUp(val, decimals = 2) {
    if (val === undefined || val === null || isNaN(val)) {
        return (0).toFixed(decimals);
    }
    const factor = Math.pow(10, decimals);
    return (Math.round((val + 1e-9) * factor) / factor).toFixed(decimals);
}

export function roundHalfUpNum(val, decimals = 2) {
    if (val === undefined || val === null || isNaN(val)) {
        return 0;
    }
    const factor = Math.pow(10, decimals);
    return Math.round((val + 1e-9) * factor) / factor;
}

export function truncDec(val, decimals = 3) {
    if (val === undefined || val === null || isNaN(val)) {
        return 0;
    }
    const factor = Math.pow(10, decimals);
    return Math.floor((val + 1e-9) * factor) / factor;
}

export function roundUpDec(val, decimals = 3) {
    if (val === undefined || val === null || isNaN(val)) {
        return 0;
    }
    const factor = Math.pow(10, decimals);
    const res = Math.ceil((val - 1e-9) * factor) / factor;
    return res === 0 ? 0 : res;
}

/**
 * Single scenario calculation formula engine (mirroring Excel).
 * Pure function with no DOM or global state dependencies.
 */
export function runScenario({
    tariffs,
    constants,
    bultos,
    tariffType,
    isCOD,
    weight,
    escala,
    declaredVal,
    discPercent,
    count,
    exRate,
    useSeguro,
    useCar,
    useCarf,
    useContenedor,
    embalajeVal = 0,
    originCode = ''
}) {
    const list = tariffs[tariffType];

    // 1. Base Freight Lookup
    let baseFreight = 0;
    if (list && list.length > 0) {
        // Find row where limit >= weight
        const matchedRow = list.find(r => r.limit >= weight);
        if (matchedRow) {
            baseFreight = matchedRow[escala] || 0;
        } else {
            // Cap at the maximum weight class
            baseFreight = list[list.length - 1][escala] || 0;
        }
    }

    // 2. Discount
    const hasDiscount = discPercent > 0;
    const discountVal = hasDiscount ? baseFreight * (discPercent / 100) : 0;
    const netFreight = roundUpDec(baseFreight - discountVal, 3); // ROUNDUP 3 decs

    // 3. TDG (Tramite de guia): if weight > 160kg, apply tdgBase
    const applyTdg = weight > 160;
    const tdgVal = applyTdg ? constants.tdgBase : 0;

    // 4. GCD (Cobro a destino): if COD, apply 10% of net flete, min gcdMin
    let gcdVal = 0;
    if (isCOD) {
        gcdVal = Math.max(netFreight * 0.1, constants.gcdMin);
    }

    // 5. CAR / CARF (mutually exclusive: if both are passed true, CAR takes precedence)
    const carVal = useCar ? constants.carBase : 0;
    const carfVal = (!useCar && useCarf) ? constants.carfBase : 0;

    // 6. Seguro (Insurance)
    let seguroVal = 0;
    if (useSeguro && declaredVal > 0) {
        if (declaredVal <= 55) {
            seguroVal = constants.seguroMin; // 1.76
        } else {
            seguroVal = declaredVal * (constants.seguroRate / 100); // 3.2%
        }
        seguroVal = roundUpDec(seguroVal, 3); // ROUNDUP 3 decs
    }

    // 7. Contenedor: 10% of Base Freight
    const containerVal = useContenedor ? (baseFreight * 0.1) : 0;

    // 7.1 Embalajes Varios
    const embalajeCost = roundUpDec(embalajeVal, 2);

    // 8. Subtotal (Base Imponible)
    const subtotal = netFreight + tdgVal + gcdVal + carVal + carfVal + seguroVal + containerVal + embalajeCost;

    // 9. IVA (16%, exento 0% para origen MTA / Porlamar según CONSULTA FLETE USD!AK14)
    // Excel: TRUNC(subtotal * 0.16, 3)
    const isTaxExempt = String(originCode).trim().toUpperCase() === 'MTA';
    const ivaVal = isTaxExempt ? 0 : truncDec(subtotal * 0.16, 3);
    
    // 10. Franqueo Postal (IPOSTEL 10%)
    // Only applies to individual bultos <= 30 kg
    let franqueoVal = 0;
    if (bultos && bultos.length > 0) {
        // Total weight sum for proportional weight sharing (Excel uses MAX(phys, vol) = weight)
        const sumBultosWeight = bultos.reduce((a, b) => a + b, 0);
        const denomWeight = Math.max(sumBultosWeight, weight);
        
        let sumFranqueo = 0;
        if (sumBultosWeight > 0 && denomWeight > 0) {
            bultos.forEach(bw => {
                if (bw <= 30) {
                    // Proportional Base Freight portion for this package
                    const propBaseFreight = (bw / denomWeight) * baseFreight;
                    // 10% of that portion
                    sumFranqueo += propBaseFreight * 0.1;
                }
            });
        } else if (weight > 0) {
            // Fallback when physical weight is 0 and volumetric weight dominates
            const perBultoWeight = weight / Math.max(1, count);
            if (perBultoWeight <= 30) {
                sumFranqueo = baseFreight * 0.1;
            }
        }
        franqueoVal = roundUpDec(sumFranqueo, 3); // ROUNDUP 3 decs
    }

    // 11. IGTF (3%)
    // Base is: Subtotal + IVA + Franqueo
    // Redondeamos la base en USD a 2 decimales para que coincida con el total en USD visualizado por el usuario
    const rawIgtfBase = subtotal + ivaVal + franqueoVal;
    const igtfBase = roundHalfUpNum(rawIgtfBase, 2);

    const igtfVal = igtfBase * 0.03;

    // 12. Total USD
    const totalUSD = igtfBase + igtfVal;

    // 13. Total Bs
    // Excel calcula el total en Bolívares convirtiendo y redondeando cada componente individualmente:
    // fleteBs = ROUNDUP(netFreight * exRate, 3)
    // compBs = ROUNDUP((tdgVal + gcdVal + carVal + carfVal + seguroVal + containerVal + embalajeCost) * exRate, 3)
    // taxBs = ROUNDUP((ivaVal + franqueoVal) * exRate, 3)
    // totalBs = ROUNDUP(fleteBs + compBs + taxBs, 3), formateado a 2 decimales
    const fleteBs = roundUpDec(netFreight * exRate, 3);
    const compBs = roundUpDec((tdgVal + gcdVal + carVal + carfVal + seguroVal + containerVal + embalajeCost) * exRate, 3);
    const taxBs = roundUpDec((ivaVal + franqueoVal) * exRate, 3);

    const totalBsRaw = roundUpDec(fleteBs + compBs + taxBs, 3);
    const totalBs = roundHalfUpNum(totalBsRaw, 2);

    return {
        baseFreight,
        discountVal,
        netFreight,
        tdgVal,
        gcdVal,
        carVal,
        carfVal,
        seguroVal,
        containerVal,
        embalajeVal: embalajeCost,
        subtotal,
        ivaVal,
        franqueoVal,
        igtfVal,
        totalUSDSinIgtf: igtfBase,
        totalUSD,
        totalBs,
        exRate,
        weight,
        escala
    };
}
