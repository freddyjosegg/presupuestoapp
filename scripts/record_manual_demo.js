const path = require('path');
const fs = require('fs');
const { spawn, execSync } = require('child_process');
const puppeteer = require('puppeteer');

const ROOT = path.resolve(__dirname, '..');
const RAW_VIDEO = path.join(__dirname, 'manual_demo_raw.mp4');
const FINAL_VIDEO = path.join(ROOT, 'manual_demo.mp4');

const sleep = (ms) => new Promise(r => setTimeout(r, ms));

async function setSubtitle(page, text) {
    await page.evaluate((msg) => {
        let box = document.getElementById('demoSubtitlePill');
        if (!box) {
            box = document.createElement('div');
            box.id = 'demoSubtitlePill';
            Object.assign(box.style, {
                position: 'fixed',
                left: '50%',
                bottom: '16px',
                transform: 'translateX(-50%)',
                maxWidth: '90vw',
                padding: '10px 16px',
                borderRadius: '999px',
                background: 'rgba(15, 23, 42, 0.88)',
                color: '#f8fafc',
                fontFamily: 'system-ui, -apple-system, sans-serif',
                fontSize: '13px',
                fontWeight: '600',
                lineHeight: '1.3',
                textAlign: 'center',
                boxShadow: '0 8px 24px rgba(0, 0, 0, 0.35)',
                border: '1px solid rgba(255, 255, 255, 0.16)',
                zIndex: '2147483647',
                pointerEvents: 'none',
                transition: 'opacity 0.25s ease'
            });
            document.body.appendChild(box);
        }
        if (!msg) {
            box.style.opacity = '0';
        } else {
            box.textContent = msg;
            box.style.opacity = '1';
        }
    }, text);
}

async function typeClean(page, selector, text, delay = 95) {
    await page.focus(selector);
    await page.evaluate((sel) => {
        const el = document.querySelector(sel);
        if (el) el.value = '';
    }, selector);
    await page.type(selector, text, { delay });
}

async function smoothScrollTo(page, selector) {
    await page.evaluate((sel) => {
        const el = document.querySelector(sel);
        if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
    }, selector);
    await sleep(900);
}

async function recordDemo() {
    let serverProc;
    let browser;
    let recorder;

    try {
        console.log('Iniciando servidor local...');
        serverProc = spawn('node', ['./server.js'], { cwd: ROOT });
        await sleep(2000);

        browser = await puppeteer.launch({
            headless: true,
            args: ['--no-sandbox', '--disable-setuid-sandbox', '--ignore-certificate-errors']
        });

        const page = await browser.newPage();
        await page.setViewport({
            width: 390,
            height: 844,
            deviceScaleFactor: 2,
            isMobile: true,
            hasTouch: true
        });

        // Stub BCV API so the demo is fast, deterministic, and shows the loading state comfortably
        await page.evaluateOnNewDocument(() => {
            const origFetch = window.fetch.bind(window);
            window.fetch = (url, opts) => {
                if (String(url).includes('dolarapi.com')) {
                    return new Promise(resolve => {
                        setTimeout(() => {
                            resolve(new Response(JSON.stringify({ promedio: 52.40 }), {
                                status: 200,
                                headers: { 'Content-Type': 'application/json' }
                            }));
                        }, 1100);
                    });
                }
                return origFetch(url, opts);
            };
        });

        console.log('Abriendo app en vista móvil (390x844)...');
        await page.goto('https://127.0.0.1:3000', { waitUntil: 'domcontentloaded', timeout: 30000 });

        recorder = await page.screencast({ path: RAW_VIDEO, format: 'mp4', fps: 30 });

        // Paso 1: Carga inicial Excel
        await setSubtitle(page, '1. Carga automática de tarifas Excel');
        await page.waitForFunction(() => {
            const ov = document.getElementById('excelLoadingOverlay');
            const st = document.querySelector('#excelStatus .status-title');
            return ov && ov.classList.contains('hidden') && st &&
                (st.textContent.includes('Excel conectado') || st.textContent.includes('Cargado de caché'));
        }, { timeout: 30000 });
        await sleep(1400);

        // Paso 2: Selección de Origen y Destino
        await setSubtitle(page, '2. Selecciona Origen (CCS) y Destino (VLP)');
        await smoothScrollTo(page, '#originInput');
        await typeClean(page, '#originInput', 'CCS', 90);
        await sleep(500);
        await page.evaluate(() => {
            const item = Array.from(document.querySelectorAll('#originList .dropdown-item'))
                .find(el => el.dataset.value === 'CCS');
            if (item) item.click();
        });
        await sleep(800);

        await typeClean(page, '#destinationInput', 'VLP', 90);
        await sleep(500);
        await page.evaluate(() => {
            const item = Array.from(document.querySelectorAll('#destinationList .dropdown-item'))
                .find(el => el.dataset.value === 'VLP');
            if (item) item.click();
        });
        await sleep(1400);

        // Paso 3: Peso Total primero y luego Cantidad de Bultos (flujo rápido)
        await setSubtitle(page, '3. Ingresa el peso total y cantidad de bultos');
        await smoothScrollTo(page, '#weightInput');
        await typeClean(page, '#weightInput', '40', 100);
        await sleep(700);

        await typeClean(page, '#bultosCount', '2', 100);
        await sleep(1400);

        // Paso 4: Peso volumétrico (cubicaje)
        await setSubtitle(page, '4. Cubicaje: Largo × Ancho × Alto / 5000');
        await smoothScrollTo(page, '#dimLargo');
        await typeClean(page, '#dimLargo', '80', 80);
        await typeClean(page, '#dimAncho', '50', 80);
        await typeClean(page, '#dimAlto', '40', 80);
        await sleep(1500);

        // Paso 5: Tasa BCV
        await setSubtitle(page, '5. Consulta la tasa oficial del BCV');
        await smoothScrollTo(page, '#btnFetchRate');
        await page.click('#btnFetchRate');
        await page.waitForFunction(() => !document.getElementById('btnFetchRate').disabled, { timeout: 10000 });
        await sleep(1400);

        // Paso 6: Servicios adicionales (CAR / CAR F excluyentes, Embalaje y Descuento)
        await setSubtitle(page, '6. Servicios: CAR y CAR F son excluyentes');
        await smoothScrollTo(page, '#chkCar');
        await page.evaluate(() => document.getElementById('chkCar').closest('label').click());
        await sleep(800);
        await page.evaluate(() => document.getElementById('chkCarf').closest('label').click());
        await sleep(900);

        await setSubtitle(page, '7. Agrega Embalajes Varios ($) o Descuento (%)');
        await smoothScrollTo(page, '#embalajeInput');
        await typeClean(page, '#embalajeInput', '10', 90);
        await typeClean(page, '#discountPercent', '5', 90);
        await sleep(1400);

        // Paso 8: Matriz comparativa
        await setSubtitle(page, '8. Compara las 4 opciones en la Matriz');
        await smoothScrollTo(page, '#cardOrigAge');
        await page.click('#cardOrigAge');
        await sleep(1100);
        await smoothScrollTo(page, '#cardDestDir');
        await page.click('#cardDestDir');
        await sleep(1300);

        // Paso 9: Recibo detallado
        await setSubtitle(page, '9. Revisa el recibo detallado en $ y Bs.');
        await smoothScrollTo(page, '#itemTotalUSD');
        await sleep(1800);

        // Paso 10: Nueva Cotización y Tema Claro/Oscuro
        await setSubtitle(page, '10. Nueva Cotización y Tema Claro / Oscuro');
        await smoothScrollTo(page, '#btnReset');
        await page.click('#btnReset');
        await sleep(1000);
        await page.click('#btnThemeToggle');
        await sleep(1100);
        await page.click('#btnThemeToggle');
        await sleep(1000);

        await setSubtitle(page, '');
        await sleep(400);

        await recorder.stop();
        recorder = null;

        console.log('Optimizando video con ffmpeg para reproducción móvil/web...');
        execSync(
            `ffmpeg -y -i "${RAW_VIDEO}" -vf "scale=780:-2" -c:v libx264 -pix_fmt yuv420p -crf 28 -preset medium -movflags +faststart "${FINAL_VIDEO}"`,
            { stdio: 'inherit' }
        );
        if (fs.existsSync(RAW_VIDEO)) fs.unlinkSync(RAW_VIDEO);

        const stats = fs.statSync(FINAL_VIDEO);
        console.log(`✅ Video generado: ${FINAL_VIDEO} (${(stats.size / 1024).toFixed(1)} KB)`);
    } finally {
        if (recorder) await recorder.stop().catch(() => {});
        if (browser) await browser.close();
        if (serverProc) serverProc.kill();
    }
}

recordDemo().catch(err => {
    console.error('❌ Error grabando demo móvil:', err);
    process.exit(1);
});
