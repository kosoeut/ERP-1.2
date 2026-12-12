import { Utils } from './utils.js';

let html5QrCode = null;
let isScanning = false;

function playBeep() {
  try {
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.type = 'sine';
    osc.frequency.setValueAtTime(1050, ctx.currentTime);
    gain.gain.setValueAtTime(0.15, ctx.currentTime);
    osc.connect(gain);
    gain.connect(ctx.destination);
    osc.start();
    osc.stop(ctx.currentTime + 0.12);
  } catch (_) {}
}

export const Scanner = {
  async open(onScanned) {
    if (!window.Html5Qrcode) {
      return Utils.toast('Barcode scanner library not loaded', 'error');
    }
    const modal = document.getElementById('scanner-modal');
    modal.classList.remove('hidden');
    modal.classList.add('flex');

    html5QrCode = new Html5Qrcode('qr-reader');
    try {
      isScanning = true;
      await html5QrCode.start(
        { facingMode: 'environment' },
        { fps: 10, qrbox: { width: 240, height: 150 } },
        async (decodedText) => {
          playBeep();
          await this.close();
          if (onScanned) onScanned(decodedText.trim());
        },
        () => {}
      );
    } catch (err) {
      isScanning = false;
      Utils.toast('Camera access denied or unavailable (HTTPS required)', 'error');
      this.close();
    }
  },

  async close() {
    const modal = document.getElementById('scanner-modal');
    modal.classList.add('hidden');
    modal.classList.remove('flex');
    if (html5QrCode && isScanning) {
      try {
        await html5QrCode.stop();
        html5QrCode.clear();
      } catch (_) {}
    }
    isScanning = false;
  }
};