const assert = require('assert');
const path = require('path');
const fs = require('fs');
const https = require('https');
const { spawn } = require('child_process');
const puppeteer = require('puppeteer');
const { runScenario, roundUpDec } = require('../js/calc.js');

const ROOT = path.resolve(__dirname, '..');

function httpsRequest(urlPath, method = 'GET') {
    return new Promise((resolve, reject) => {
        const req = https.request(
            {
                hostname: '127.0.0.1',
                port: 3000,
                path: urlPath,
                method,
                rejectUnauthorized: false
            },
            res => {
                let body = '';
                res.on('data', chunk => (body += chunk));
                res.on('end', () => resolve({ status: res.statusCode, headers: res.headers, body }));
            }
        );
        req.on('error', reject);
        req.end();
    });
}

async function runTests() {
    let failures = 0;
    const check = (name, fn) => {
        try {
            fn();
            console.log(`✅ PASS: ${name}`);
        } catch (err) {
            failures++;
            console.error(`❌ FAIL: ${name}\n   ${err.message}`);
        }
    };
    const checkAsync = async (name, fn) => {
        try {
            await fn();
            console.log(`✅ PASS: ${name}`);
        } catch (err) {
            failures++;
            console.error(`❌ FAIL: ${name}\n   ${err.message}`);
        }
    };

    // 1. Calc: MTA (Porlamar) IVA 0% exemption
    check('Calc: Origen MTA debe estar exento de IVA (0%)', () => {
        const res = runScenario({
            tariffs: { direccion: [{ limit: 50, Y01: 100 }] },
            constants: { tdgBase: 0.6, gcdMin: 0.8, carBase: 1.2, carfBase: 1.8, seguroMin: 1.76, seguroRate: 3.2 },
            bultos: [40],
            tariffType: 'direccion',
            isCOD: false,
            weight: 40,
            escala: 'Y01',
            declaredVal: 0,
            discPercent: 0,
            count: 1,
            exRate: 40,
            useSeguro: false,
            useCar: false,
            useCarf: false,
            useContenedor: false,
            originCode: 'MTA'
        });
        assert.strictEqual(res.ivaVal, 0, `Se esperaba IVA 0 para MTA, obtenido ${res.ivaVal}`);
    });

    // 2. Calc: Franqueo Postal with volWeight > physWeight > 0
    check('Calc: Franqueo Postal debe usar MAX(sumBultosWeight, weight) como denominador cuando domina cubaje', () => {
        const res = runScenario({
            tariffs: { direccion: [{ limit: 50, Y01: 100 }] },
            constants: { tdgBase: 0.6, gcdMin: 0.8, carBase: 1.2, carfBase: 1.8, seguroMin: 1.76, seguroRate: 3.2 },
            bultos: [10],
            tariffType: 'direccion',
            isCOD: false,
            weight: 40, // volumetric weight > physical 10
            escala: 'Y01',
            declaredVal: 0,
            discPercent: 0,
            count: 1,
            exRate: 40,
            useSeguro: false,
            useCar: false,
            useCarf: false,
            useContenedor: false
        });
        const expected = roundUpDec((10 / 40) * 100 * 0.1, 3); // 2.5
        assert.strictEqual(res.franqueoVal, expected, `Esperado ${expected}, obtenido ${res.franqueoVal}`);
    });

    // 3. API latest-excel.js: method guard & CORS
    await checkAsync('API: latest-excel.js debe rechazar POST (405) y no mezclar * con Credentials', async () => {
        const handler = require('../api/latest-excel.js');
        let statusCode = 200;
        const headers = {};
        const res = {
            setHeader: (k, v) => { headers[k] = v; },
            status: (code) => { statusCode = code; return res; },
            json: () => res,
            end: () => res
        };
        handler({ method: 'POST' }, res);
        assert.strictEqual(statusCode, 405, `Se esperaba 405 para POST, obtenido ${statusCode}`);
        assert.notStrictEqual(headers['Access-Control-Allow-Credentials'], 'true', 'No debe combinar * con Credentials: true');
    });

    // 4. SW & Manifest checks
    check('SW: debe validar origen propio y extensión case-insensitive', () => {
        const sw = fs.readFileSync(path.join(ROOT, 'sw.js'), 'utf8');
        assert.ok(sw.includes('self.location.origin'), 'sw.js debe validar url.origin === self.location.origin antes de cachear');
        assert.ok(sw.includes('.toLowerCase()'), 'sw.js debe normalizar pathname a minúsculas para .xlsm/.xlsx');
    });

    check('Manifest: no debe combinar "any maskable" en un mismo purpose', () => {
        const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, 'manifest.json'), 'utf8'));
        for (const icon of manifest.icons || []) {
            assert.notStrictEqual(icon.purpose, 'any maskable', 'manifest.json no debe mezclar "any maskable"');
        }
    });

    // 5. Server & UI E2E checks
    let serverProc;
    let browser;
    try {
        serverProc = spawn('node', ['./server.js'], { cwd: ROOT });
        await new Promise(r => setTimeout(r, 2000));

        await checkAsync('Server: debe bloquear key.pem, .git/HEAD (403) y directorios como /DB (no 500)', async () => {
            const rKey = await httpsRequest('/key.pem');
            const rGit = await httpsRequest('/.git/HEAD');
            const rDir = await httpsRequest('/DB');
            assert.strictEqual(rKey.status, 403, `/key.pem devolvió ${rKey.status}`);
            assert.strictEqual(rGit.status, 403, `/.git/HEAD devolvió ${rGit.status}`);
            assert.ok(rDir.status === 403 || rDir.status === 404, `/DB devolvió ${rDir.status} en lugar de 403/404`);
        });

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

        await checkAsync('Worker: catálogos sin DES/ORI inválidos y CCS preservado como CARACAS', async () => {
            const info = await page.evaluate(() => {
                const origItems = Array.from(document.querySelectorAll('#originList .dropdown-item')).map(el => ({
                    code: el.dataset.value,
                    text: el.textContent.trim()
                }));
                const destItems = Array.from(document.querySelectorAll('#destinationList .dropdown-item')).map(el => ({
                    code: el.dataset.value,
                    text: el.textContent.trim()
                }));
                return { origItems, destItems };
            });
            assert.ok(!info.origItems.some(i => i.code === 'DES'), 'origins no debe contener DES');
            assert.ok(!info.destItems.some(i => i.code === 'ORI'), 'destinations no debe contener ORI');
            const ccs = info.origItems.find(i => i.code === 'CCS');
            assert.ok(ccs && ccs.text.toUpperCase().includes('CARACAS'), `CCS corrupto: ${JSON.stringify(ccs)}`);
        });

        await checkAsync('UI: filtro de dropdown debe restablecerse al seleccionar un ítem', async () => {
            await page.evaluate(() => {
                const inp = document.getElementById('originInput');
                inp.value = 'CARACAS';
                inp.dispatchEvent(new Event('input'));
                const ccsItem = Array.from(document.querySelectorAll('#originList .dropdown-item'))
                    .find(el => el.dataset.value === 'CCS');
                ccsItem.click();
            });
            const hiddenCount = await page.evaluate(() => {
                return Array.from(document.querySelectorAll('#originList .dropdown-item'))
                    .filter(el => el.style.display === 'none').length;
            });
            assert.strictEqual(hiddenCount, 0, `Quedaron ${hiddenCount} ítems ocultos tras seleccionar en el dropdown`);
        });

        await checkAsync('UI: descuento > 100% debe limitarse a 100% (sin total negativo) y btnSyncBultos >= 1', async () => {
            await page.evaluate(() => {
                const dest = Array.from(document.querySelectorAll('#destinationList .dropdown-item'))
                    .find(el => el.dataset.value === 'VLP');
                dest.click();
                const w = document.getElementById('weightInput');
                w.value = '40';
                w.dispatchEvent(new Event('input'));
                const disc = document.getElementById('discountPercent');
                disc.value = '150';
                disc.dispatchEvent(new Event('input'));
            });
            const netText = await page.$eval('#itemNetUSD', el => el.textContent.trim());
            assert.strictEqual(netText, '$0.00', `Con 150% descuento el flete neto debe ser $0.00, fue ${netText}`);

            await page.evaluate(() => {
                const bc = document.getElementById('bultosCount');
                bc.value = '-2';
                document.getElementById('btnSyncBultos').click();
            });
            const firstBulto = await page.$eval('#bultosInputsContainer input', el => parseFloat(el.value));
            assert.ok(firstBulto >= 0, `Peso de bulto quedó negativo: ${firstBulto}`);
        });

        await checkAsync('UI: overlay de carga Excel oculto tras cargar y BCV muestra estado localizado al consultar', async () => {
            const overlayHidden = await page.$eval('#excelLoadingOverlay', el => el.classList.contains('hidden'));
            assert.strictEqual(overlayHidden, true, '#excelLoadingOverlay debe estar oculto una vez cargado el Excel');

            // Stub window.fetch para simular respuesta BCV con retardo determinista (sin depender de red externa)
            await page.evaluate(() => {
                const origFetch = window.fetch.bind(window);
                window.fetch = (url, opts) => {
                    if (String(url).includes('dolarapi.com')) {
                        return new Promise(resolve => {
                            setTimeout(() => {
                                resolve(new Response(JSON.stringify({ promedio: 50.25 }), {
                                    status: 200,
                                    headers: { 'Content-Type': 'application/json' }
                                }));
                            }, 350);
                        });
                    }
                    return origFetch(url, opts);
                };
            });

            await page.click('#btnFetchRate');
            const duringLoad = await page.evaluate(() => ({
                btnDisabled: document.getElementById('btnFetchRate').disabled,
                loadingVisible: !document.getElementById('rateLoadingText').classList.contains('hidden'),
                overlayStillHidden: document.getElementById('excelLoadingOverlay').classList.contains('hidden')
            }));
            assert.strictEqual(duringLoad.btnDisabled, true, 'btnFetchRate debe deshabilitarse durante la consulta BCV');
            assert.strictEqual(duringLoad.loadingVisible, true, '#rateLoadingText debe mostrarse durante la consulta BCV');
            assert.strictEqual(duringLoad.overlayStillHidden, true, 'La consulta BCV no debe bloquear toda la app con el overlay');

            await page.waitForFunction(() => !document.getElementById('btnFetchRate').disabled, { timeout: 5000 });
            const afterLoad = await page.evaluate(() => ({
                rateVal: document.getElementById('exchangeRate').value,
                loadingHidden: document.getElementById('rateLoadingText').classList.contains('hidden')
            }));
            assert.strictEqual(afterLoad.rateVal, '50.25', `Tasa esperada 50.25, obtenida ${afterLoad.rateVal}`);
            assert.strictEqual(afterLoad.loadingHidden, true, '#rateLoadingText debe ocultarse al terminar');
        });

        await checkAsync('UI: versión v1.1.0 sincronizada entre package.json, footer y modal de ayuda', async () => {
            const pkg = JSON.parse(fs.readFileSync(path.join(ROOT, 'package.json'), 'utf8'));
            const expectedVersion = `v${pkg.version}`;
            const uiVersions = await page.evaluate(() => {
                return Array.from(document.querySelectorAll('[data-app-version]')).map(el => el.textContent.trim());
            });
            assert.ok(uiVersions.length >= 3, 'Deben existir al menos 3 elementos [data-app-version] (footer, badge y novedades)');
            for (const v of uiVersions) {
                assert.strictEqual(v, expectedVersion, `Versión UI ${v} no coincide con ${expectedVersion}`);
            }
            const hasReleaseNotes = await page.$eval('.release-notes-box', el => el.textContent.includes('5.000 kg'));
            assert.strictEqual(hasReleaseNotes, true, 'Falta bloque de novedades en #helpModal');
        });

        await checkAsync('UI: aviso de nueva versión (#updateBanner) inicia oculto y permite posponer', async () => {
            const initiallyHidden = await page.$eval('#updateBanner', el => el.classList.contains('hidden'));
            assert.strictEqual(initiallyHidden, true, '#updateBanner debe iniciar oculto');

            // Simular aparición del banner y clic en "Después"
            await page.evaluate(() => {
                document.getElementById('updateBanner').classList.remove('hidden');
            });
            const visibleNow = await page.$eval('#updateBanner', el => !el.classList.contains('hidden'));
            assert.strictEqual(visibleNow, true, '#updateBanner debe poder mostrarse');

            await page.click('#btnDismissUpdate');
            const hiddenAfterDismiss = await page.$eval('#updateBanner', el => el.classList.contains('hidden'));
            assert.strictEqual(hiddenAfterDismiss, true, '#btnDismissUpdate debe ocultar #updateBanner');
        });

        await checkAsync('UI: compatibilidad iOS (viewport-fit, safe-area, 16px móvil y hint Safari)', async () => {
            const viewport = await page.$eval('meta[name="viewport"]', el => el.content);
            assert.ok(viewport.includes('viewport-fit=cover'), 'viewport debe incluir viewport-fit=cover');

            const cssText = fs.readFileSync(path.join(ROOT, 'css', 'style.css'), 'utf8');
            assert.ok(cssText.includes('safe-area-inset-bottom'), 'style.css debe usar safe-area-inset-bottom');
            assert.ok(cssText.includes('font-size: 16px'), 'style.css debe fijar font-size: 16px en móvil');

            // En desktop/Linux no debe mostrarse #iosInstallHint
            const hiddenDesktop = await page.$eval('#iosInstallHint', el => el.classList.contains('hidden'));
            assert.strictEqual(hiddenDesktop, true, '#iosInstallHint debe estar oculto fuera de iOS');

            // Simular iPhone Safari en nueva pestaña para verificar que se muestra y se puede cerrar
            const iosPage = await browser.newPage();
            await iosPage.setUserAgent('Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Mobile/15E148 Safari/604.1');
            await iosPage.setViewport({ width: 390, height: 844, isMobile: true, hasTouch: true });
            await iosPage.goto('https://127.0.0.1:3000', { waitUntil: 'load', timeout: 30000 });

            const visibleOnIos = await iosPage.$eval('#iosInstallHint', el => !el.classList.contains('hidden'));
            assert.strictEqual(visibleOnIos, true, '#iosInstallHint debe mostrarse en iPhone Safari no standalone');

            await iosPage.click('#btnDismissIosHint');
            const dismissedOnIos = await iosPage.$eval('#iosInstallHint', el => el.classList.contains('hidden'));
            const storedFlag = await iosPage.evaluate(() => localStorage.getItem('presupuestoapp_ios_hint_dismissed'));
            assert.strictEqual(dismissedOnIos, true, '#btnDismissIosHint debe ocultar el aviso en iOS');
            assert.strictEqual(storedFlag, '1', 'Debe persistir presupuestoapp_ios_hint_dismissed en localStorage');
            await iosPage.close();
        });
    } finally {
        if (browser) await browser.close();
        if (serverProc) serverProc.kill();
    }

    if (failures > 0) {
        console.error(`\n❌ ${failures} prueba(s) fallaron.`);
        process.exit(1);
    }
    console.log('\n✅ TODAS LAS PRUEBAS DE AUDITORÍA PASARON.');
}

runTests().catch(err => {
    console.error('❌ ERROR FATAL:', err);
    process.exit(1);
});
