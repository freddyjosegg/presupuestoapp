const assert = require('assert');
const fs = require('fs');
const path = require('path');
const https = require('https');
const { spawn } = require('child_process');
const puppeteer = require('puppeteer');

const ROOT = path.resolve(__dirname, '..');

async function runTests() {
    let failures = 0;

    function check(name, fn) {
        try {
            fn();
            console.log(`✅ PASS: ${name}`);
        } catch (err) {
            failures++;
            console.error(`❌ FAIL: ${name}\n   -> ${err.message}`);
        }
    }

    async function checkAsync(name, fn) {
        try {
            await fn();
            console.log(`✅ PASS: ${name}`);
        } catch (err) {
            failures++;
            console.error(`❌ FAIL: ${name}\n   -> ${err.message}`);
        }
    }

    // 1. Service Worker must exclude /api/ from cache
    check('SW: debe excluir rutas /api/ del caché', () => {
        const swContent = fs.readFileSync(path.join(ROOT, 'sw.js'), 'utf8');
        assert.ok(
            swContent.includes("url.pathname.startsWith('/api/')"),
            "sw.js no excluye url.pathname.startsWith('/api/') del caché"
        );
    });

    // 2. server.js must handle missing certs, malformed URI, and safe path traversal
    await checkAsync('Server: debe iniciar sin key.pem/cert.pem previos y resistir URL malformada (/%ZZ)', async () => {
        const serverProc = spawn('node', ['./server.js'], { cwd: ROOT });
        let stderr = '';
        serverProc.stderr.on('data', d => { stderr += d.toString(); });

        try {
            await new Promise((resolve, reject) => {
                const timer = setTimeout(() => resolve(), 2500);
                serverProc.on('exit', (code) => {
                    clearTimeout(timer);
                    reject(new Error(`server.js terminó prematuramente con código ${code}: ${stderr}`));
                });
            });

            // Send malformed URI /%ZZ and verify server stays alive and responds 400
            const status = await new Promise((resolve, reject) => {
                const req = https.get('https://127.0.0.1:3000/%ZZ', { rejectUnauthorized: false }, (res) => {
                    res.resume();
                    resolve(res.statusCode);
                });
                req.on('error', reject);
            });
            assert.strictEqual(status, 400, `Esperaba 400 para /%ZZ, recibió ${status}`);
        } finally {
            serverProc.kill('SIGTERM');
        }
    });

    // 3-7. Puppeteer E2E tests against the real app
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

        // Helper to select origin & destination
        await page.evaluate(() => {
            const selectFirst = (inputId, listId, code) => {
                const inp = document.getElementById(inputId);
                const list = document.getElementById(listId);
                const item = Array.from(list.querySelectorAll('.dropdown-item')).find(el => el.dataset.value === code)
                    || list.querySelector('.dropdown-item');
                if (item) item.click();
                return inp.dataset.value;
            };
            selectFirst('originInput', 'originList', 'VLP');
            selectFirst('destinationInput', 'destinationList', 'CCS');
        });

        // 3. Volumetric weight > physical weight (0 kg physical, 20 kg volumetric) must still charge Franqueo Postal (10%)
        await checkAsync('Cálculo: Franqueo Postal debe aplicarse cuando domina el peso volumétrico', async () => {
            await page.evaluate(() => {
                const w = document.getElementById('weightInput');
                w.value = '0';
                w.dispatchEvent(new Event('input'));

                const l = document.getElementById('dimLargo');
                const a = document.getElementById('dimAncho');
                const h = document.getElementById('dimAlto');
                l.value = '100';
                a.value = '50';
                h.value = '20'; // 100*50*20/5000 = 20 kg
                l.dispatchEvent(new Event('input'));
            });

            const franqueoHidden = await page.$eval('#itemFranqueoRow', el => el.classList.contains('hidden'));
            const franqueoText = await page.$eval('#itemFranqueoUSD', el => el.textContent.trim());
            assert.strictEqual(franqueoHidden, false, 'itemFranqueoRow quedó oculto con peso volumétrico de 20kg');
            assert.notStrictEqual(franqueoText, '$0.00', 'Franqueo Postal fue $0.00 con peso volumétrico de 20kg');
        });

        // 4. CAR and CAR F mutual exclusion
        await checkAsync('UI: CAR y CAR F no pueden estar activos al mismo tiempo', async () => {
            await page.evaluate(() => {
                const car = document.getElementById('chkCar');
                const carf = document.getElementById('chkCarf');
                car.checked = false;
                carf.checked = false;
                car.click();
            });
            let carChecked = await page.$eval('#chkCar', el => el.checked);
            assert.strictEqual(carChecked, true, 'chkCar debería estar marcado');

            await page.evaluate(() => {
                document.getElementById('chkCarf').click();
            });
            carChecked = await page.$eval('#chkCar', el => el.checked);
            const carfChecked = await page.$eval('#chkCarf', el => el.checked);
            assert.strictEqual(carfChecked, true, 'chkCarf debería estar marcado');
            assert.strictEqual(carChecked, false, 'chkCar debió desmarcarse al activar chkCarf');

            // Both can be unchecked
            await page.evaluate(() => {
                document.getElementById('chkCarf').click();
            });
            const bothOff = await page.evaluate(() => !document.getElementById('chkCar').checked && !document.getElementById('chkCarf').checked);
            assert.strictEqual(bothOff, true, 'Ambos CAR y CAR F deben poder quedar desactivados');
        });

        // 5. Reset button must hide residual receipt rows (discount, seguro, tdg, etc.)
        await checkAsync('UI: Nueva Cotización debe ocultar filas residuales del recibo', async () => {
            await page.evaluate(() => {
                const disc = document.getElementById('discountPercent');
                disc.value = '10';
                disc.dispatchEvent(new Event('input'));
                const seg = document.getElementById('chkSeguro');
                if (!seg.checked) seg.click();
            });

            await page.click('#btnReset');

            const residualVisible = await page.evaluate(() => {
                const ids = ['discountRow', 'fleteNetoRow', 'itemSeguroRow', 'itemTdgRow', 'itemGcdRow', 'itemCarRow', 'itemCarfRow', 'itemContenedorRow', 'itemEmbalajeRow'];
                return ids.filter(id => !document.getElementById(id).classList.contains('hidden'));
            });
            assert.deepStrictEqual(residualVisible, [], `Filas residuales visibles tras reset: ${residualVisible.join(', ')}`);
        });

        // 6. Editing destinationInput manually must clear dataset.value and prices
        await checkAsync('UI: Editar texto de Destino sin seleccionar debe limpiar dataset.value', async () => {
            await page.evaluate(() => {
                const destList = document.getElementById('destinationList');
                const item = destList.querySelector('.dropdown-item');
                if (item) item.click();
                const destInp = document.getElementById('destinationInput');
                destInp.value = '';
                destInp.dispatchEvent(new Event('input'));
            });
            const destVal = await page.$eval('#destinationInput', el => el.dataset.value || '');
            assert.strictEqual(destVal, '', 'destinationInput.dataset.value no se limpió al borrar el texto');
        });

        // 7. showToast must not inject raw HTML
        await checkAsync('Seguridad: showToast no debe interpretar HTML arbitrario', async () => {
            // Trigger handleExcelFile with a malicious filename or check toast DOM
            await page.evaluate(() => {
                const dt = new DataTransfer();
                const file = new File(['bad'], '<img src=x id=xssTest>.txt', { type: 'text/plain' });
                dt.items.add(file);
                const inp = document.getElementById('excelFileInput');
                inp.files = dt.files;
                inp.dispatchEvent(new Event('change'));
            });
            const hasImg = await page.$('#toast img#xssTest');
            assert.strictEqual(hasImg, null, 'Se inyectó HTML dentro de #toast');
        });
    } catch (err) {
        failures++;
        console.error(`❌ FAIL (E2E Setup): ${err.message}`);
    } finally {
        if (browser) await browser.close();
        if (serverProc) serverProc.kill('SIGTERM');
    }

    if (failures > 0) {
        console.error(`\n❌ ${failures} prueba(s) fallaron (esperado antes de aplicar los fixes).`);
        process.exit(1);
    }
    console.log('\n✅ TODAS LAS PRUEBAS DE REGRESIÓN PASARON.');
}

runTests();
