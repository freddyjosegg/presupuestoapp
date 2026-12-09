const assert = require('assert');
const path = require('path');
const fs = require('fs');
const XLSX = require('../js/xlsx.full.min.js');
const { roundUpDec, runScenario } = require('../js/calc.js');

// === CARGAR BASE DE DATOS LOCAL ===
function loadLocalDatabase() {
    const dbDir = path.resolve(__dirname, '../DB');
    const files = fs.readdirSync(dbDir);
    const excelFile = files.find(file => {
        const ext = path.extname(file).toLowerCase();
        return (ext === '.xlsx' || ext === '.xlsm') && !file.startsWith('~$');
    });

    if (!excelFile) {
        throw new Error('No se encontró el archivo Excel de tarifas.');
    }

    const filePath = path.join(dbDir, excelFile);
    const fileBuffer = fs.readFileSync(filePath);
    const workbook = XLSX.read(fileBuffer, { type: 'buffer' });

    const sheet_dir = workbook.Sheets['TARIFA ENTREGA A DIRECCION USD'];
    const sheet_age = workbook.Sheets['TARIFA CONSIGNADO AGENCIA USD'];
    [sheet_dir, sheet_age].forEach(sheet => {
        if (sheet && sheet['!ref']) {
            const parts = sheet['!ref'].split(':');
            if (parts.length === 2) {
                const endRow = parts[1].replace(/^[A-Z]+/i, '');
                sheet['!ref'] = `A1:P${endRow}`;
            }
        }
    });

    const getCellValue = (sheet, address, defaultValue) => {
        const cell = sheet[address];
        if (!cell) return defaultValue;
        const val = parseFloat(cell.v);
        return isNaN(val) ? defaultValue : val;
    };

    const constants = {
        tdgBase: getCellValue(sheet_dir, 'O23', 0.6),
        gcdMin: getCellValue(sheet_dir, 'O26', 0.8),
        carBase: getCellValue(sheet_dir, 'O29', 1.2),
        carfBase: getCellValue(sheet_dir, 'O32', 1.8),
        seguroMin: getCellValue(sheet_dir, 'O36', 1.76),
        seguroRate: getCellValue(sheet_dir, 'O37', 3.2),
        containerMin: getCellValue(sheet_dir, 'O40', 0.75)
    };

    const parseTariffLimit = (label, fallbackCell) => {
        const match = label.match(/(\d+(?:[.,]\d+)?)/);
        if (match) {
            const parsed = parseFloat(match[1].replace(',', '.'));
            if (!isNaN(parsed)) return parsed;
        }
        const fallback = parseFloat(fallbackCell);
        return isNaN(fallback) ? NaN : fallback;
    };

    const parseTariffRows = (sheet) => {
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
        const tariffsList = [];
        for (let i = 7; i < rows.length; i++) {
            const row = rows[i];
            if (!row) continue;
            const label = row[0] ? String(row[0]).trim() : '';
            if (!label) continue;
            const limit = parseTariffLimit(label, row[1]);
            if (isNaN(limit)) continue;
            tariffsList.push({
                label,
                limit,
                Y01: parseFloat(row[2]) || 0,
                Y02: parseFloat(row[3]) || 0,
                Y03: parseFloat(row[4]) || 0,
                Y04: parseFloat(row[5]) || 0,
                Y05: parseFloat(row[6]) || 0
            });
        }
        return tariffsList.sort((a, b) => a.limit - b.limit);
    };

    const tariffs = {
        direccion: parseTariffRows(sheet_dir),
        agencia: parseTariffRows(sheet_age)
    };

    return { tariffs, constants };
}

// === PRUEBAS UNITARIAS DE CASOS MATEMÁTICOS ===
function testMath() {
    console.log('Iniciando Pruebas Unitarias de Fórmulas Matemáticas...');
    const { tariffs, constants } = loadLocalDatabase();

    // --- Caso 1: Caso Base con 40kg, Origen Dirección, Escala Y03, Valor Declarado $55, Tasa de cambio 36.50 ---
    console.log('Ejecutando Caso 1 (40kg, Y03, con Seguro Mínimo)...');
    const bultos1 = [40];
    const res1 = runScenario({
        tariffs, constants, bultos: bultos1,
        tariffType: 'direccion', isCOD: false, weight: 40, escala: 'Y03',
        declaredVal: 55, discPercent: 0, count: 1, exRate: 36.50,
        useSeguro: true, useCar: false, useCarf: false, useContenedor: false
    });
    // Valores de tarifa esperados para Y03 en rango de 40kg:
    // flete base para 40kg en Y03 es $98.65
    assert.ok(Math.abs(res1.baseFreight - 98.65) < 0.01, 'Flete base incorrecto');
    assert.ok(Math.abs(res1.netFreight - 98.65) < 0.01, 'Flete neto con 0% descuento incorrecto');
    // Subtotal: flete + seguro mínimo ($1.76) = 98.65 + 1.76 = 100.41
    assert.ok(Math.abs(res1.subtotal - 100.41) < 0.01, 'Subtotal incorrecto');
    // IVA: TRUNC(100.41 * 0.16, 3) = 16.065
    assert.ok(Math.abs(res1.ivaVal - 16.065) < 0.01, 'IVA incorrecto');
    // Franqueo: Bulto es 40 > 30, por lo que aplica 0 de franqueo (solo aplica a bultos <= 30)
    assert.ok(res1.franqueoVal === 0, 'Franqueo Ipostel incorrecto para bulto > 30kg');
    // IGTF Base: round(100.41 + 16.065 + 0, 2) = round(116.475, 2) = 116.48
    // IGTF: 116.48 * 0.03 = 3.4944 (y total con IGTF = 116.48 + 3.4944 = 119.9744 -> visual es 119.97)
    assert.ok(Math.abs(res1.totalUSDSinIgtf - 116.48) < 0.01, 'Total USD sin IGTF incorrecto');
    assert.ok(Math.abs(res1.totalUSD - (116.48 * 1.03)) < 0.01, 'Total USD con IGTF incorrecto');
    // Total Bs (Fórmula de Excel de redondeo por componente):
    // fleteBs = roundup(98.65 * 36.5, 3) = roundup(3600.725, 3) = 3600.725
    // compBs = roundup(1.76 * 36.5, 3) = roundup(64.24, 3) = 64.240
    // taxBs = roundup(16.065 * 36.5, 3) = roundup(586.3725, 3) = 586.373
    // totalBsRaw = roundup(3600.725 + 64.240 + 586.373, 3) = roundup(4251.338, 3) = 4251.338
    // totalBs = roundHalfUp(4251.338, 2) = 4251.34
    assert.ok(Math.abs(res1.totalBs - 4251.34) < 0.1, 'Total Bolívares incorrecto para el Caso 1');

    // --- Caso 2: Peso > 160kg (Aplica TDG), con CAR (excluyente con CARF), Contenedor y Descuento del 10% ---
    console.log('Ejecutando Caso 2 (200kg, Y01, con TDG, Contenedor, CAR y 10% Descuento)...');
    const bultos2 = [200];
    const res2 = runScenario({
        tariffs, constants, bultos: bultos2,
        tariffType: 'direccion', isCOD: false, weight: 200, escala: 'Y01',
        declaredVal: 0, discPercent: 10, count: 1, exRate: 38.20,
        useSeguro: false, useCar: true, useCarf: false, useContenedor: true
    });
    
    // Si peso es 200kg, el flete base para Y01 es $159.56
    // Descuento 10% = 15.956
    // netFreight = roundup(159.56 - 15.956, 3) = roundup(143.604, 3) = 143.604
    assert.ok(Math.abs(res2.baseFreight - 159.56) < 0.01, 'Flete base Y01 incorrecto');
    assert.ok(Math.abs(res2.netFreight - 143.60) < 0.01, 'Flete neto con 10% descuento incorrecto');
    
    // TDG = 0.6 (peso > 160)
    assert.ok(Math.abs(res2.tdgVal - 0.6) < 0.01, 'Trámite de guía incorrecto');
    // Contenedor: 10% del Flete Base = 15.956
    assert.ok(Math.abs(res2.containerVal - 15.956) < 0.01, 'Cargo por contenedor incorrecto');
    // CAR (1.2) activo y CARF (0) inactivo
    assert.ok(Math.abs(res2.carVal - 1.2) < 0.01, 'CAR incorrecto');
    assert.strictEqual(res2.carfVal, 0, 'CARF debe ser 0 cuando solo CAR está activo');

    // Invariante de exclusión mutua: si ambos llegan true, CARF permanece en 0
    const res2Mutex = runScenario({
        tariffs, constants, bultos: bultos2,
        tariffType: 'direccion', isCOD: false, weight: 200, escala: 'Y01',
        declaredVal: 0, discPercent: 10, count: 1, exRate: 38.20,
        useSeguro: false, useCar: true, useCarf: true, useContenedor: true
    });
    assert.ok(Math.abs(res2Mutex.carVal - 1.2) < 0.01, 'CAR debe prevalecer');
    assert.strictEqual(res2Mutex.carfVal, 0, 'CARF debe anularse si CAR también es true');

    // --- Caso 3: Bulto pequeño (<= 30kg) donde IPOSTEL (10%) sí aplica ---
    console.log('Ejecutando Caso 3 (15kg, Y02, con IPOSTEL)...');
    const bultos3 = [15];
    const res3 = runScenario({
        tariffs, constants, bultos: bultos3,
        tariffType: 'direccion', isCOD: false, weight: 15, escala: 'Y02',
        declaredVal: 0, discPercent: 0, count: 1, exRate: 36.50,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    
    // Flete base de 15kg en Y02 = $45.60 (referencia aproximada)
    // Franqueo: 10% de flete base ($45.60 * 0.1) = $4.56 ya que bulto es <= 30
    assert.ok(Math.abs(res3.franqueoVal - roundUpDec(res3.baseFreight * 0.1, 3)) < 0.01, 'IPOSTEL no se aplicó o se calculó mal para bulto <= 30kg');

    // --- Caso 4: Embalajes Varios ($15.50) con IVA y conversión a Bs ---
    console.log('Ejecutando Caso 4 (Embalajes Varios de $15.50)...');
    const bultos4 = [40];
    const res4 = runScenario({
        tariffs, constants, bultos: bultos4,
        tariffType: 'direccion', isCOD: false, weight: 40, escala: 'Y03',
        declaredVal: 0, discPercent: 0, count: 1, exRate: 36.50,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false, embalajeVal: 15.50
    });
    // Subtotal esperado: flete (98.65) + embalaje (15.50) = 114.15
    assert.ok(Math.abs(res4.embalajeVal - 15.50) < 0.01, 'Monto de embalaje incorrecto');
    assert.ok(Math.abs(res4.subtotal - 114.15) < 0.01, 'Subtotal con embalaje incorrecto');
    // IVA esperado: TRUNC(114.15 * 0.16, 3) = 18.264
    assert.ok(Math.abs(res4.ivaVal - 18.264) < 0.01, 'IVA con embalaje incorrecto');
    // Franqueo: bulto > 30, no aplica IPOSTEL
    assert.strictEqual(res4.franqueoVal, 0, 'Franqueo debe ser 0 para bulto > 30kg');
    // IGTF Base: round(114.15 + 18.264, 2) = 132.41
    assert.ok(Math.abs(res4.totalUSDSinIgtf - 132.41) < 0.01, 'Total USD sin IGTF incorrecto');
    // compBs: roundup(15.50 * 36.50, 3) = roundup(565.75, 3) = 565.750
    // fleteBs: roundup(98.65 * 36.50, 3) = 3600.725
    // taxBs: roundup(18.264 * 36.50, 3) = roundup(666.636, 3) = 666.636
    // totalBsRaw = roundup(3600.725 + 565.750 + 666.636, 3) = roundup(4833.111, 3) = 4833.111 -> 4833.11
    assert.ok(Math.abs(res4.totalBs - 4833.11) < 0.1, 'Total Bs con embalaje incorrecto');

    // --- Caso 5: Tarifas > 250 kg en Agencia y corrección fila 251/252 kg en Dirección ---
    console.log('Ejecutando Caso 5 (Agencia 251/500/5000 kg y Dirección 251/252 kg)...');
    assert.strictEqual(tariffs.direccion.length, 5001, 'Dirección debe cargar 5001 filas (0.5..5000 kg)');
    assert.strictEqual(tariffs.agencia.length, 5001, 'Agencia debe cargar 5001 filas (0.5..5000 kg)');

    const resDir251 = runScenario({
        tariffs, constants, bultos: [251],
        tariffType: 'direccion', isCOD: false, weight: 251, escala: 'Y01',
        declaredVal: 0, discPercent: 0, count: 1, exRate: 36.50,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    const resDir252 = runScenario({
        tariffs, constants, bultos: [252],
        tariffType: 'direccion', isCOD: false, weight: 252, escala: 'Y01',
        declaredVal: 0, discPercent: 0, count: 1, exRate: 36.50,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    assert.ok(Math.abs(resDir251.baseFreight - 179.96) < 0.01, 'Dirección 251 kg Y01 debe ser $179.96');
    assert.ok(Math.abs(resDir252.baseFreight - 180.36) < 0.01, 'Dirección 252 kg Y01 debe ser $180.36');

    const resAge5000 = runScenario({
        tariffs, constants, bultos: [5000],
        tariffType: 'agencia', isCOD: false, weight: 5000, escala: 'Y03',
        declaredVal: 55, discPercent: 0, count: 1, exRate: 0,
        useSeguro: true, useCar: false, useCarf: false, useContenedor: false
    });
    assert.ok(Math.abs(resAge5000.baseFreight - 3443.42) < 0.01, 'Agencia 5000 kg Y03 debe coincidir con Excel ($3443.42)');
    assert.ok(Math.abs(resAge5000.totalUSDSinIgtf - 3997.10) < 0.02, 'Agencia 5000 kg Y03 total sin IGTF debe coincidir con Excel ($3997.10)');

    console.log('✅ TODAS LAS PRUEBAS UNITARIAS MATEMÁTICAS PASARON EXITOSAMENTE.');
}

testMath();
