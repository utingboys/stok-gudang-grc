/**
 * Smart Multi-Engine QR & Barcode Scanner (100% lokal di browser — 0 beban server)
 * Mendukung:
 *  1. Native Browser BarcodeDetector (QR + Code 128 + Code 39 + EAN)
 *  2. jsQR Multi-Scale (1600px, 1100px, 750px, 500px) — hilangkan noise & moire layar
 *  3. jsQR Multi-Region Crop (tengah, kiri, kanan, 4 kuadran) — baca QR kecil di foto lebar
 *  4. jsQR Adaptive Contrast & Thresholding — atasi silau layar & pencahayaan redup gudang
 *  5. Html5Qrcode fallback — untuk barcode 1D Code 128
 */
window.GRCScanner = (function () {
    function playBeep() {
        try {
            const AudioCtx = window.AudioContext || window.webkitAudioContext;
            if (!AudioCtx) return;
            const ctx = new AudioCtx();
            const osc = ctx.createOscillator();
            const gain = ctx.createGain();
            osc.type = "sine";
            osc.frequency.value = 1040;
            gain.gain.value = 0.08;
            osc.connect(gain);
            gain.connect(ctx.destination);
            osc.start();
            setTimeout(() => {
                osc.stop();
                ctx.close();
            }, 110);
        } catch (_) {}
    }

    async function loadImageSource(file) {
        if (typeof createImageBitmap === "function") {
            try {
                const bmp = await createImageBitmap(file);
                return {
                    source: bmp,
                    width: bmp.width,
                    height: bmp.height,
                    cleanup: () => bmp.close(),
                };
            } catch (_) {}
        }
        return new Promise((resolve, reject) => {
            const img = new Image();
            const url = URL.createObjectURL(file);
            img.onload = () => {
                resolve({
                    source: img,
                    width: img.naturalWidth || img.width,
                    height: img.naturalHeight || img.height,
                    cleanup: () => URL.revokeObjectURL(url),
                });
            };
            img.onerror = (e) => {
                URL.revokeObjectURL(url);
                reject(e);
            };
            img.src = url;
        });
    }

    function drawRegionToCanvas(imgObj, sx, sy, sw, sh, targetMaxDim, pad = 28) {
        let dw = Math.max(1, Math.round(sw));
        let dh = Math.max(1, Math.round(sh));
        if (dw > targetMaxDim || dh > targetMaxDim) {
            const ratio = Math.min(targetMaxDim / dw, targetMaxDim / dh);
            dw = Math.max(1, Math.round(dw * ratio));
            dh = Math.max(1, Math.round(dh * ratio));
        }
        const cw = dw + pad * 2;
        const ch = dh + pad * 2;
        const canvas = document.createElement("canvas");
        canvas.width = cw;
        canvas.height = ch;
        const ctx = canvas.getContext("2d", { willReadFrequently: true });
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, cw, ch);
        ctx.drawImage(imgObj.source, sx, sy, sw, sh, pad, pad, dw, dh);
        return { canvas, ctx, width: cw, height: ch };
    }

    function runJsQR(ctx, w, h) {
        if (typeof jsQR !== "function") return null;
        const imgData = ctx.getImageData(0, 0, w, h);
        const result = jsQR(imgData.data, w, h, { inversionAttempts: "attemptBoth" });
        return result && result.data ? result.data.trim() : null;
    }

    function runJsQRThresholded(ctx, w, h, thresholds) {
        if (typeof jsQR !== "function") return null;
        const orig = ctx.getImageData(0, 0, w, h).data;
        const buf = new Uint8ClampedArray(orig.length);

        // Hitung luminansi rata-rata untuk auto-threshold adaptif
        let sumLuma = 0;
        const pixelCount = w * h;
        const lumaArr = new Uint8Array(pixelCount);
        for (let i = 0, p = 0; i < orig.length; i += 4, p++) {
            const l = (orig[i] * 77 + orig[i + 1] * 150 + orig[i + 2] * 29) >> 8;
            lumaArr[p] = l;
            sumLuma += l;
        }
        const avgLuma = Math.round(sumLuma / Math.max(pixelCount, 1));
        const allThresholds = [avgLuma, Math.max(40, avgLuma - 28), Math.min(220, avgLuma + 28), ...thresholds];

        for (const th of allThresholds) {
            for (let i = 0, p = 0; i < orig.length; i += 4, p++) {
                const v = lumaArr[p] >= th ? 255 : 0;
                buf[i] = v;
                buf[i + 1] = v;
                buf[i + 2] = v;
                buf[i + 3] = 255;
            }
            const res = jsQR(buf, w, h, { inversionAttempts: "attemptBoth" });
            if (res && res.data) return res.data.trim();
        }
        return null;
    }

    async function tryNativeDetector(drawable) {
        if (typeof BarcodeDetector === "undefined") return null;
        try {
            const supported = typeof BarcodeDetector.getSupportedFormats === "function"
                ? await BarcodeDetector.getSupportedFormats()
                : ["qr_code", "code_128", "code_39", "ean_13"];
            const wanted = ["qr_code", "code_128", "code_39", "code_93", "ean_13", "ean_8", "itf", "codabar"]
                .filter((f) => supported.includes(f));
            if (wanted.length === 0) return null;
            const detector = new BarcodeDetector({ formats: wanted });
            const found = await detector.detect(drawable);
            if (found && found.length > 0 && found[0].rawValue) {
                return found[0].rawValue.trim();
            }
        } catch (_) {}
        return null;
    }

    async function tryHtml5QrFallback(file) {
        if (typeof Html5Qrcode === "undefined") return null;
        let el = document.getElementById("__grcOffscreenScanner");
        if (!el) {
            el = document.createElement("div");
            el.id = "__grcOffscreenScanner";
            el.style.cssText = "position:fixed;left:-9999px;top:0;width:320px;height:320px;opacity:0;pointer-events:none;";
            document.body.appendChild(el);
        }
        try {
            const reader = new Html5Qrcode("__grcOffscreenScanner", { verbose: false });
            const decoded = await reader.scanFile(file, false);
            return decoded ? decoded.trim() : null;
        } catch (_) {
            return null;
        }
    }

    /**
     * Dekode QR / Barcode dari File foto kamera HP atau galeri.
     */
    async function decodePhotoFile(file) {
        const imgObj = await loadImageSource(file);
        try {
            const W = imgObj.width;
            const H = imgObj.height;

            // Tahap 1: Native Browser BarcodeDetector (full image)
            let code = await tryNativeDetector(imgObj.source);
            if (code) return { code, engine: "Native BarcodeDetector" };

            // Tahap 2: jsQR Multi-Scale Full Frame (hilangkan moire layar & noise kamera HP)
            for (const dim of [1400, 960, 680, 480]) {
                const { canvas, ctx, width, height } = drawRegionToCanvas(imgObj, 0, 0, W, H, dim);
                code = runJsQR(ctx, width, height);
                if (code) return { code, engine: `jsQR Full (${dim}px)` };
                if (dim === 960) {
                    code = await tryNativeDetector(canvas);
                    if (code) return { code, engine: "Native BarcodeDetector (960px)" };
                }
            }

            // Tahap 3: Multi-Region Overlapping Crops (baca QR kecil di dalam foto kartu/layar lebar)
            const crops = [
                [0.15, 0.15, 0.70, 0.70], // Tengah besar
                [0.25, 0.25, 0.50, 0.50], // Tengah fokus
                [0.00, 0.00, 0.60, 1.00], // Separuh kiri (posisi QR pada label cetak)
                [0.40, 0.00, 0.60, 1.00], // Separuh kanan
                [0.00, 0.00, 0.60, 0.60], // Kuadran kiri-atas
                [0.40, 0.00, 0.60, 0.60], // Kuadran kanan-atas
                [0.00, 0.40, 0.60, 0.60], // Kuadran kiri-bawah
                [0.40, 0.40, 0.60, 0.60], // Kuadran kanan-bawah
            ];

            for (const [rx, ry, rw, rh] of crops) {
                const sx = Math.round(W * rx);
                const sy = Math.round(H * ry);
                const sw = Math.round(W * rw);
                const sh = Math.round(H * rh);
                const { canvas, ctx, width, height } = drawRegionToCanvas(imgObj, sx, sy, sw, sh, 760);
                code = runJsQR(ctx, width, height);
                if (code) return { code, engine: "jsQR Smart Crop" };
                code = await tryNativeDetector(canvas);
                if (code) return { code, engine: "Native Smart Crop" };
            }

            // Tahap 4: Adaptive Thresholding & High Contrast (atasi silau layar / cahaya gelap)
            for (const [rx, ry, rw, rh] of [
                [0.0, 0.0, 1.0, 1.0],
                [0.15, 0.15, 0.70, 0.70],
                [0.0, 0.0, 0.60, 1.0],
            ]) {
                const { ctx, width, height } = drawRegionToCanvas(
                    imgObj,
                    Math.round(W * rx),
                    Math.round(H * ry),
                    Math.round(W * rw),
                    Math.round(H * rh),
                    760
                );
                code = runJsQRThresholded(ctx, width, height, [95, 130, 165]);
                if (code) return { code, engine: "jsQR High-Contrast" };
            }

            // Tahap 5: Fallback Html5Qrcode (untuk foto barcode 1D Code 128 murni)
            const full900 = drawRegionToCanvas(imgObj, 0, 0, W, H, 1000);
            const pngFile = await new Promise((resolve) =>
                full900.canvas.toBlob(
                    (b) => resolve(b ? new File([b], "scan.png", { type: "image/png" }) : file),
                    "image/png"
                )
            );
            code = (await tryHtml5QrFallback(file)) || (await tryHtml5QrFallback(pngFile));
            if (code) return { code, engine: "Barcode 1D Fallback" };

            return null;
        } finally {
            imgObj.cleanup();
        }
    }

    /**
     * Kamera Live super cepat menggunakan getUserMedia + Native BarcodeDetector + jsQR full-frame.
     */
    function createLiveCameraController(videoEl, onDecoded, onError) {
        let stream = null;
        let timer = null;
        let active = false;
        let busy = false;
        const canvas = document.createElement("canvas");
        const ctx = canvas.getContext("2d", { willReadFrequently: true });

        async function stop() {
            active = false;
            if (timer) {
                clearInterval(timer);
                timer = null;
            }
            if (stream) {
                stream.getTracks().forEach((t) => t.stop());
                stream = null;
            }
            if (videoEl) {
                videoEl.srcObject = null;
            }
        }

        async function start() {
            if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
                const isHttpLan = location.protocol === "http:" && !["localhost", "127.0.0.1"].includes(location.hostname);
                onError(
                    isHttpLan
                        ? "Kamera Live diblokir browser karena akses HP memakai HTTP biasa. Gunakan tombol 'Foto QR / Barcode' atau aktifkan chrome://flags / HTTPS."
                        : "Browser atau perangkat ini tidak mendukung akses kamera."
                );
                return false;
            }
            try {
                stream = await navigator.mediaDevices.getUserMedia({
                    video: {
                        facingMode: { ideal: "environment" },
                        width: { ideal: 1280 },
                        height: { ideal: 720 },
                    },
                    audio: false,
                });
                videoEl.srcObject = stream;
                videoEl.setAttribute("playsinline", "true");
                await videoEl.play();
                active = true;

                timer = setInterval(async () => {
                    if (!active || busy || videoEl.readyState < 2) return;
                    busy = true;
                    try {
                        const vw = videoEl.videoWidth;
                        const vh = videoEl.videoHeight;
                        if (!vw || !vh) return;
                        const scale = Math.min(1, 800 / Math.max(vw, vh));
                        canvas.width = Math.round(vw * scale);
                        canvas.height = Math.round(vh * scale);
                        ctx.drawImage(videoEl, 0, 0, canvas.width, canvas.height);

                        let code = await tryNativeDetector(canvas);
                        if (!code) {
                            code = runJsQR(ctx, canvas.width, canvas.height);
                        }
                        if (code) {
                            playBeep();
                            await stop();
                            onDecoded(code);
                        }
                    } finally {
                        busy = false;
                    }
                }, 140);
                return true;
            } catch (err) {
                await stop();
                onError("Tidak dapat membuka kamera live (izin ditolak, kamera tidak ditemukan, atau diblokir HTTP LAN). Gunakan tombol 'Foto QR / Barcode' atau Scanner USB.");
                return false;
            }
        }

        return {
            start,
            stop,
            isActive: () => active,
        };
    }

    return {
        playBeep,
        decodePhotoFile,
        createLiveCameraController,
    };
})();
