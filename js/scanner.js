/**
 * バーコードスキャナー制御モジュール (QuaggaJS)
 * 誤読防止のため以下を実施:
 * 1. EAN-13 (ean_reader) に限定
 * 2. 978 / 979 始まりの13桁のみ許可（日本の2段目 192... を除外）
 * 3. ISBN-13 チェックディジットの厳密検証
 * 4. 同じ有効ISBNを3回検出したときのみ確定（ピント合わせ中の誤読を排除）
 */
const REQUIRED_CONSECUTIVE_HITS = 3;

export class BarcodeScanner {
  constructor(targetSelector, onDetectedCallback, onErrorCallback) {
    this.targetSelector = targetSelector;
    this.onDetectedCallback = onDetectedCallback;
    this.onErrorCallback = onErrorCallback;
    this.active = false;
    this._hitCounts = new Map();
    this._boundHandler = this._handleDetected.bind(this);
  }

  start() {
    if (this.active) return;
    if (typeof window.Quagga === 'undefined') {
      if (this.onErrorCallback) {
        this.onErrorCallback('バーコード読み取りライブラリの読み込みに失敗しました。');
      }
      return;
    }

    const targetEl = document.querySelector(this.targetSelector);
    if (!targetEl) return;

    this._hitCounts.clear();
    targetEl.innerHTML = '';
    this.active = true;

    window.Quagga.init(
      {
        inputStream: {
          name: 'Live',
          type: 'LiveStream',
          target: targetEl,
          constraints: {
            facingMode: { ideal: 'environment' },
            width: { min: 640 },
            height: { min: 480 }
          }
        },
        decoder: {
          readers: ['ean_reader']
        },
        locate: true
      },
      (err) => {
        if (err) {
          this.active = false;
          targetEl.innerHTML = '<span>カメラを起動できませんでした</span>';
          if (this.onErrorCallback) {
            this.onErrorCallback('カメラの初期化に失敗しました。ブラウザのカメラ権限を確認してください。');
          }
          return;
        }
        window.Quagga.start();
        window.Quagga.onDetected(this._boundHandler);
      }
    );
  }

  stop() {
    if (!this.active && typeof window.Quagga === 'undefined') return;
    try {
      if (typeof window.Quagga !== 'undefined') {
        window.Quagga.offDetected(this._boundHandler);
        if (this.active) {
          window.Quagga.stop();
        }
      }
    } catch (_) {
      // ignore
    }
    this.active = false;
    this._hitCounts.clear();
    const targetEl = document.querySelector(this.targetSelector);
    if (targetEl) {
      targetEl.innerHTML = '<span>「スキャン開始」を押すとカメラが起動します</span>';
    }
  }

  _handleDetected(data) {
    if (!this.active || !data || !data.codeResult || !data.codeResult.code) return;
    const code = String(data.codeResult.code).replace(/[-\s]/g, '').trim();

    // 978 / 979 で始まる13桁 ISBN-13 以外は無視（2段目の 192... や誤読を排除）
    if (!/^97[89]\d{10}$/.test(code)) {
      return;
    }

    // EAN-13 チェックディジット検証
    if (!isValidIsbn13(code)) {
      return;
    }

    const nextCount = (this._hitCounts.get(code) || 0) + 1;
    this._hitCounts.set(code, nextCount);

    if (nextCount < REQUIRED_CONSECUTIVE_HITS) {
      return;
    }

    this.stop();
    if (this.onDetectedCallback) {
      this.onDetectedCallback(code);
    }
  }
}

export function isValidIsbn13(code) {
  if (!/^\d{13}$/.test(code)) return false;
  let sum = 0;
  for (let i = 0; i < 12; i++) {
    const digit = Number(code[i]);
    sum += i % 2 === 0 ? digit : digit * 3;
  }
  const checkDigit = (10 - (sum % 10)) % 10;
  return checkDigit === Number(code[12]);
}
