const assert = require('assert');
const path = require('path');
const fs = require('fs');
const { spawn } = require('child_process');
const puppeteer = require('puppeteer');
const XLSX = require('../js/xlsx.full.min.js');
const { roundHalfUp, roundUpDec, runScenario } = require('../js/calc.js');

const ROOT = path.resolve(__dirname, '..');

function parseTariffLimit(label, fallbackCell) {
    const match = label.match(/(\d+(?:[.,]\d+)?)/);
    if (match) {
        const parsed = parseFloat(match[1].replace(',', '.'));
        if (!isNaN(parsed)) return parsed;
    }
    const fallback = parseFloat(fallbackCell);
    return isNaN(fallback) ? NaN : fallback;
}

function loadFullDatabase() {
    const dbDir = path.join(ROOT, 'DB');
    const files = fs.readdirSync(dbDir);
    const excelFile = files.find(f => {
        const ext = path.extname(f).toLowerCase();
        return (ext === '.xlsx' || ext === '.xlsm') && !f.startsWith('~$');
    });
    assert.ok(excelFile, 'No se encontró el archivo Excel en DB/');

    const workbook = XLSX.read(fs.readFileSync(path.join(dbDir, excelFile)), { type: 'buffer' });
    const sheet_cf = workbook.Sheets['CONSULTA FLETE USD'];
    const sheet_dir = workbook.Sheets['TARIFA ENTREGA A DIRECCION USD'];
    const sheet_age = workbook.Sheets['TARIFA CONSIGNADO AGENCIA USD'];
    [sheet_cf, sheet_dir, sheet_age].forEach(sheet => {
        if (sheet && sheet['!ref']) {
            const parts = sheet['!ref'].split(':');
            if (parts.length === 2) {
                const endRow = parts[1].replace(/^[A-Z]+/i, '');
                sheet['!ref'] = `A1:P${endRow}`;
            }
        }
    });

    const cfRows = XLSX.utils.sheet_to_json(sheet_cf, { header: 1 });
    const routes = {};
    for (let i = 1; i < cfRows.length; i++) {
        const row = cfRows[i];
        if (!row || !row[1] || !row[3]) continue;
        const originCode = String(row[1]).trim().toUpperCase();
        const destCode = String(row[3]).trim().toUpperCase();
        const escala = row[5] ? String(row[5]).trim() : '';
        const kms = parseFloat(row[6]) || 0;
        routes[`${originCode}_${destCode}`] = { escala, kms };
    }

    const originsSet = new Set();
    let startedOrig = false;
    for (let i = 2; i < cfRows.length; i++) {
        const row = cfRows[i];
        const c = row && row[8] ? String(row[8]).trim().toUpperCase() : null;
        if (!c) {
            if (startedOrig) break;
            continue;
        }
        if (c === 'O' || c === 'ORIGEN') continue;
        startedOrig = true;
        originsSet.add(c);
    }

    const destSet = new Set();
    let startedDest = false;
    for (let i = 2; i < cfRows.length; i++) {
        const row = cfRows[i];
        const c = row && row[12] ? String(row[12]).trim().toUpperCase() : null;
        if (!c) {
            if (startedDest) break;
            continue;
        }
        if (c === 'O' || c === 'DESTINO') continue;
        startedDest = true;
        destSet.add(c);
    }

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

    const parseTariffRows = (sheet) => {
        const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
        const list = [];
        for (let i = 7; i < rows.length; i++) {
            const row = rows[i];
            if (!row) continue;
            const label = row[0] ? String(row[0]).trim() : '';
            if (!label) continue;
            const limit = parseTariffLimit(label, row[1]);
            if (isNaN(limit)) continue;
            list.push({
                label,
                limit,
                Y01: parseFloat(row[2]) || 0,
                Y02: parseFloat(row[3]) || 0,
                Y03: parseFloat(row[4]) || 0,
                Y04: parseFloat(row[5]) || 0,
                Y05: parseFloat(row[6]) || 0
            });
        }
        return list.sort((a, b) => a.limit - b.limit);
    };

    return {
        routes,
        originsSet,
        destSet,
        constants,
        tariffs: {
            direccion: parseTariffRows(sheet_dir),
            agencia: parseTariffRows(sheet_age)
        }
    };
}

function findRouteByScale(db, targetScale) {
    for (const [key, val] of Object.entries(db.routes)) {
        if (val.escala !== targetScale) continue;
        const [orig, dest] = key.split('_');
        if (db.originsSet.has(orig) && db.destSet.has(dest)) {
            return { orig, dest, escala: val.escala };
        }
    }
    return null;
}

function formatBsExpected(value) {
    if (value === undefined || value === null || isNaN(value)) return '0,00';
    const parts = roundHalfUp(value, 2).split('.');
    parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    return parts.join(',');
}

function runEngineSimulationTests(db) {
    console.log('\n=== CAPA 1: Simulación de Presupuestos Reales (Rutas Excel + Motor js/calc.js) ===');
    const { tariffs, constants, routes } = db;

    const scales = ['Y01', 'Y02', 'Y03', 'Y04', 'Y05'];
    const sampleRoutes = {};
    for (const sc of scales) {
        const r = findRouteByScale(db, sc);
        assert.ok(r, `Debe existir al menos una ruta válida en catálogo para escala ${sc}`);
        sampleRoutes[sc] = r;
    }

    // 1. Mínimo 0.5 kg en las 5 escalas (paquete pequeño con IPOSTEL 10%)
    for (const sc of scales) {
        const r = sampleRoutes[sc];
        const res = runScenario({
            tariffs, constants, bultos: [0.5],
            tariffType: 'direccion', isCOD: false, weight: 0.5, escala: r.escala,
            declaredVal: 0, discPercent: 0, count: 1, exRate: 40.0,
            useSeguro: false, useCar: false, useCarf: false, useContenedor: false
        });
        assert.ok(res.baseFreight > 0, `${r.orig}->${r.dest} (${sc}) 0.5kg debe tener flete > 0`);
        assert.strictEqual(res.franqueoVal, roundUpDec(res.baseFreight * 0.1, 3), `${sc} 0.5kg debe aplicar 10% IPOSTEL`);
        assert.strictEqual(res.tdgVal, 0, `${sc} 0.5kg no debe aplicar TDG`);
    }
    console.log('✅ 1. Mínimo 0.5 kg + IPOSTEL validado en todas las escalas (Y01..Y05)');

    // 2. Seguro > $55 (3.2%) y GCD mínimo ($0.80) vs 10%
    const resLowCod = runScenario({
        tariffs, constants, bultos: [0.5],
        tariffType: 'agencia', isCOD: true, weight: 0.5, escala: 'Y01',
        declaredVal: 200, discPercent: 0, count: 1, exRate: 40.0,
        useSeguro: true, useCar: false, useCarf: false, useContenedor: false
    });
    assert.ok(Math.abs(resLowCod.seguroVal - 6.40) < 0.001, 'Seguro para $200 debe ser 3.2% = $6.40');
    const expectedGcdLow = Math.max(resLowCod.netFreight * 0.1, constants.gcdMin);
    assert.ok(Math.abs(resLowCod.gcdVal - expectedGcdLow) < 0.001, 'GCD debe respetar mínimo o 10%');
    console.log('✅ 2. Seguro > $55 (3.2%) y GCD mínimo/porcentual validados');

    // 3. Multi-bulto mixto [10, 25, 45] (80 kg total): solo 10 y 25 (35/80) llevan IPOSTEL
    const resMulti = runScenario({
        tariffs, constants, bultos: [10, 25, 45],
        tariffType: 'direccion', isCOD: true, weight: 80, escala: sampleRoutes.Y02.escala,
        declaredVal: 50, discPercent: 5, count: 3, exRate: 42.5,
        useSeguro: true, useCar: true, useCarf: false, useContenedor: false, embalajeVal: 10
    });
    const expectedFranqueoMulti = roundUpDec(((10 / 80) * resMulti.baseFreight * 0.1) + ((25 / 80) * resMulti.baseFreight * 0.1), 3);
    assert.strictEqual(resMulti.franqueoVal, expectedFranqueoMulti, 'IPOSTEL multi-bulto mixto debe ser proporcional solo a bultos <= 30 kg');
    assert.ok(Math.abs(resMulti.seguroVal - 1.76) < 0.001, 'Seguro <= $55 debe aplicar mínimo $1.76');
    console.log('✅ 3. Multi-bulto mixto [10, 25, 45] con IPOSTEL proporcional validado');

    // 4. Peso volumétrico dominante (físico 0): <= 30 kg/bulto vs > 30 kg/bulto
    const resVolSmall = runScenario({
        tariffs, constants, bultos: [0, 0],
        tariffType: 'direccion', isCOD: false, weight: 40, escala: 'Y03',
        declaredVal: 0, discPercent: 0, count: 2, exRate: 40,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    assert.strictEqual(resVolSmall.franqueoVal, roundUpDec(resVolSmall.baseFreight * 0.1, 3), 'Volumétrico 20kg/bulto debe aplicar IPOSTEL');

    const resVolLarge = runScenario({
        tariffs, constants, bultos: [0, 0],
        tariffType: 'direccion', isCOD: false, weight: 80, escala: 'Y03',
        declaredVal: 0, discPercent: 0, count: 2, exRate: 40,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    assert.strictEqual(resVolLarge.franqueoVal, 0, 'Volumétrico 40kg/bulto (>30kg) no debe aplicar IPOSTEL');
    console.log('✅ 4. Peso volumétrico dominante (<=30kg vs >30kg por bulto) validado');

    // 5. Frontera TDG (160 kg vs 161 kg) y Carga Pesada Agencia (500 kg y 5000 kg)
    const res160 = runScenario({
        tariffs, constants, bultos: [160],
        tariffType: 'direccion', isCOD: false, weight: 160, escala: 'Y04',
        declaredVal: 0, discPercent: 0, count: 1, exRate: 40,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    const res161 = runScenario({
        tariffs, constants, bultos: [161],
        tariffType: 'direccion', isCOD: false, weight: 161, escala: 'Y04',
        declaredVal: 0, discPercent: 0, count: 1, exRate: 40,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    assert.strictEqual(res160.tdgVal, 0, '160 kg no debe cobrar TDG');
    assert.strictEqual(res161.tdgVal, 0.6, '161 kg debe cobrar TDG ($0.60)');

    const ccsVlp = routes['CCS_VLP'];
    assert.ok(ccsVlp && ccsVlp.escala === 'Y03', 'Ruta CCS_VLP debe ser Y03');
    const resAge500 = runScenario({
        tariffs, constants, bultos: [500],
        tariffType: 'agencia', isCOD: false, weight: 500, escala: ccsVlp.escala,
        declaredVal: 0, discPercent: 0, count: 1, exRate: 0,
        useSeguro: false, useCar: false, useCarf: false, useContenedor: false
    });
    const resAge5000 = runScenario({
        tariffs, constants, bultos: [5000],
        tariffType: 'agencia', isCOD: false, weight: 5000, escala: ccsVlp.escala,
        declaredVal: 55, discPercent: 0, count: 1, exRate: 0,
        useSeguro: true, useCar: false, useCarf: false, useContenedor: false
    });
    assert.ok(resAge500.baseFreight > tariffs.agencia[250].Y03, 'Agencia 500 kg debe superar tarifa de 250 kg');
    assert.ok(Math.abs(resAge5000.baseFreight - 3443.42) < 0.01, 'Agencia 5000 kg Y03 debe ser $3443.42');
    console.log('✅ 5. Frontera TDG (160 vs 161 kg) y Agencia 500/5000 kg validados');

    // 6. Ruta inexistente (#N/A)
    assert.strictEqual(routes['ZZZ_XXX'], undefined, 'Ruta inexistente no debe existir en catálogo');
    console.log('✅ 6. Detección de ruta inexistente (#N/A) validada');

    return sampleRoutes;
}

async function runBrowserE2EQuotes(db, sampleRoutes) {
    console.log('\n=== CAPA 2: Simulación E2E de Presupuestos Reales en Navegador (Puppeteer) ===');
    let serverProc;
    let browser;
    try {
        serverProc = spawn('node', ['./server.js'], { cwd: ROOT });
        await new Promise(r => setTimeout(r, 2000));

        browser = await puppeteer.launch({
            headless: true,
            args: ['--no-sandbox', '--disable-setuid-sandbox', '--ignore-certificate-errors']
        });
        const page = await browser.newPage();
        await page.setViewport({ width: 1280, height: 900 });

        await page.goto('https://127.0.0.1:3000', { waitUntil: 'load', timeout: 30000 });
        await page.waitForFunction(() => {
            const t = document.querySelector('#excelStatus .status-title');
            return t && (t.textContent.includes('Excel conectado') || t.textContent.includes('Cargado de caché local'));
        }, { timeout: 25000 });

        const selectRouteInUI = async (orig, dest) => {
            await page.evaluate((o, d) => {
                const pick = (inputId, listId, code) => {
                    const list = document.getElementById(listId);
                    const item = Array.from(list.querySelectorAll('.dropdown-item')).find(el => el.dataset.value === code);
                    if (!item) throw new Error(`No se encontró ${code} en ${listId}`);
                    item.click();
                };
                pick('originInput', 'originList', o);
                pick('destinationInput', 'destinationList', d);
            }, orig, dest);
        };

        // --- Presupuesto E2E A: CCS -> VLP (Y03), 5000 kg, Seguro $55 (réplica exacta captura Excel) ---
        await selectRouteInUI('CCS', 'VLP');
        await page.evaluate(() => {
            document.getElementById('weightInput').value = '5000';
            document.getElementById('weightInput').dispatchEvent(new Event('input'));
            document.getElementById('bultosCount').value = '1';
            document.getElementById('bultosCount').dispatchEvent(new Event('input'));
            document.getElementById('declaredValue').value = '55';
            document.getElementById('declaredValue').dispatchEvent(new Event('input'));
            document.getElementById('exchangeRate').value = '0';
            document.getElementById('exchangeRate').dispatchEvent(new Event('input'));

            const chkSeguro = document.getElementById('chkSeguro');
            if (!chkSeguro.checked) chkSeguro.click();
        });

        const expectedA = runScenario({
            tariffs: db.tariffs, constants: db.constants, bultos: [5000],
            tariffType: 'agencia', isCOD: false, weight: 5000, escala: 'Y03',
            declaredVal: 55, discPercent: 0, count: 1, exRate: 0,
            useSeguro: true, useCar: false, useCarf: false, useContenedor: false
        });
        const uiOrigAgeUSD = await page.$eval('#matrixUSD_origAge', el => el.textContent);
        assert.ok(
            uiOrigAgeUSD.includes(`$${roundHalfUp(expectedA.totalUSDSinIgtf, 2)}`),
            `CCS->VLP 5000kg Agencia esperado $${roundHalfUp(expectedA.totalUSDSinIgtf, 2)}, obtenido ${uiOrigAgeUSD}`
        );
        console.log(`✅ E2E A (CCS->VLP 5000kg Agencia): ${uiOrigAgeUSD}`);

        // --- Presupuesto E2E B: Ruta Y01, multi-bulto [10, 25, 45], Seguro $200, CAR F, Contenedor, 10% Desc, Embalaje $12.50, Tasa 45.25 Bs ---
        const rY01 = sampleRoutes.Y01;
        await selectRouteInUI(rY01.orig, rY01.dest);
        await page.evaluate(() => {
            const setVal = (id, v) => {
                const el = document.getElementById(id);
                el.value = String(v);
                el.dispatchEvent(new Event('input'));
            };
            setVal('dimLargo', 0);
            setVal('dimAncho', 0);
            setVal('dimAlto', 0);
            setVal('bultosCount', 3);

            // Sincronizar lista de bultos y asignar [10, 25, 45]
            const inputs = document.querySelectorAll('#bultosInputsContainer input');
            const weights = [10, 25, 45];
            if (inputs.length !== weights.length) {
                throw new Error(`Se esperaban ${weights.length} inputs de bultos, encontrados ${inputs.length}`);
            }
            inputs.forEach((inp, idx) => {
                inp.value = String(weights[idx]);
                inp.dispatchEvent(new Event('input'));
            });

            setVal('declaredValue', 200);
            setVal('discountPercent', 10);
            setVal('embalajeInput', 12.5);
            setVal('exchangeRate', 45.25);

            const ensureChecked = (id, want) => {
                const el = document.getElementById(id);
                if (el.checked !== want) el.click();
            };
            ensureChecked('chkSeguro', true);
            ensureChecked('chkCar', false);
            ensureChecked('chkCarf', true);
            ensureChecked('chkContenedor', true);
        });

        const modes = [
            { key: 'origDir', cardId: 'cardOrigDir', tariffType: 'direccion', isCOD: false },
            { key: 'origAge', cardId: 'cardOrigAge', tariffType: 'agencia', isCOD: false },
            { key: 'destDir', cardId: 'cardDestDir', tariffType: 'direccion', isCOD: true },
            { key: 'destAge', cardId: 'cardDestAge', tariffType: 'agencia', isCOD: true }
        ];

        for (const m of modes) {
            const exp = runScenario({
                tariffs: db.tariffs, constants: db.constants, bultos: [10, 25, 45],
                tariffType: m.tariffType, isCOD: m.isCOD, weight: 80, escala: rY01.escala,
                declaredVal: 200, discPercent: 10, count: 3, exRate: 45.25,
                useSeguro: true, useCar: false, useCarf: true, useContenedor: true, embalajeVal: 12.5
            });

            const matrixUSD = await page.$eval(`#matrixUSD_${m.key}`, el => el.textContent);
            const matrixBs = await page.$eval(`#matrixBs_${m.key}`, el => el.textContent);
            assert.ok(matrixUSD.includes(`$${roundHalfUp(exp.totalUSDSinIgtf, 2)}`), `Matriz ${m.key} USD incorrecto: ${matrixUSD}`);
            assert.strictEqual(matrixBs, `Bs. ${formatBsExpected(exp.totalBs)}`, `Matriz ${m.key} Bs incorrecto: ${matrixBs}`);

            await page.click(`#${m.cardId}`);
            const itemBase = await page.$eval('#itemBaseUSD', el => el.textContent.trim());
            const itemTotal = await page.$eval('#itemTotalUSD', el => el.textContent.trim());
            const itemTotalBs = await page.$eval('#itemTotalBs', el => el.textContent.trim());
            const gcdHidden = await page.$eval('#itemGcdRow', el => el.classList.contains('hidden'));

            assert.strictEqual(itemBase, `$${roundHalfUp(exp.baseFreight, 2)}`, `Recibo ${m.key} baseFreight incorrecto`);
            assert.ok(itemTotal.includes(`$${roundHalfUp(exp.totalUSDSinIgtf, 2)}`), `Recibo ${m.key} totalUSD incorrecto`);
            assert.strictEqual(itemTotalBs, `Bs. ${formatBsExpected(exp.totalBs)}`, `Recibo ${m.key} totalBs incorrecto`);
            assert.strictEqual(gcdHidden, !m.isCOD, `Recibo ${m.key} visibilidad GCD incorrecta`);
        }
        console.log(`✅ E2E B (${rY01.orig}->${rY01.dest} ${rY01.escala}, multi-bulto + todos los cargos + 4 tarjetas): OK`);

        // --- Presupuesto E2E C: Ruta Y05, peso volumétrico dominante (0 físico, 20 kg volumétrico) ---
        const rY05 = sampleRoutes.Y05;
        await page.click('#btnReset');
        await selectRouteInUI(rY05.orig, rY05.dest);
        await page.evaluate(() => {
            const setVal = (id, v) => {
                const el = document.getElementById(id);
                el.value = String(v);
                el.dispatchEvent(new Event('input'));
            };
            setVal('weightInput', 0);
            setVal('bultosCount', 1);
            setVal('dimLargo', 100);
            setVal('dimAncho', 50);
            setVal('dimAlto', 20); // 20 kg
            setVal('exchangeRate', 40);
        });

        const expC = runScenario({
            tariffs: db.tariffs, constants: db.constants, bultos: [0],
            tariffType: 'direccion', isCOD: false, weight: 20, escala: rY05.escala,
            declaredVal: 55, discPercent: 0, count: 1, exRate: 40,
            useSeguro: true, useCar: false, useCarf: false, useContenedor: false
        });
        const uiPesoFinal = await page.$eval('#valPesoFinal', el => el.textContent.trim());
        const uiY05Dir = await page.$eval('#matrixUSD_origDir', el => el.textContent.trim());
        const franqueoHidden = await page.$eval('#itemFranqueoRow', el => el.classList.contains('hidden'));
        assert.strictEqual(uiPesoFinal, '20.000', `Peso final volumétrico esperado 20.000, obtenido ${uiPesoFinal}`);
        assert.ok(uiY05Dir.includes(`$${roundHalfUp(expC.totalUSDSinIgtf, 2)}`), `Y05 volumétrico USD incorrecto: ${uiY05Dir}`);
        assert.strictEqual(franqueoHidden, false, 'Franqueo debe mostrarse en Y05 volumétrico 20kg');
        console.log(`✅ E2E C (${rY05.orig}->${rY05.dest} ${rY05.escala}, volumétrico dominante): ${uiY05Dir}`);

        console.log('\n✅ TODA LA BATERÍA DE PRESUPUESTOS REALES PASÓ EXITOSAMENTE.');
    } finally {
        if (browser) await browser.close();
        if (serverProc) serverProc.kill();
    }
}

async function main() {
    const db = loadFullDatabase();
    const sampleRoutes = runEngineSimulationTests(db);
    await runBrowserE2EQuotes(db, sampleRoutes);
}

main().catch(err => {
    console.error('❌ ERROR EN BATERÍA DE PRESUPUESTOS REALES:', err);
    process.exit(1);
});
