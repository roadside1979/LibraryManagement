/**
 * バーコードスキャナー制御モジュール (QuaggaJS)
 * 日本の書籍2段バーコードの下段(192...)誤読を避け、ISBN(978/979の13桁または10桁)を優先検出します。
 */
export class BarcodeScanner {
  constructor(targetSelector, onDetectedCallback, onErrorCallback) {
    this.targetSelector = targetSelector;
    this.onDetectedCallback = onDetectedCallback;
    this.onErrorCallback = onErrorCallback;
    this.active = false;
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
          readers: ['ean_reader', 'ean_8_reader', 'code_128_reader', 'upc_reader']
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
    const targetEl = document.querySelector(this.targetSelector);
    if (targetEl) {
      targetEl.innerHTML = '<span>「スキャン開始」を押すとカメラが起動します</span>';
    }
  }

  _handleDetected(data) {
    if (!data || !data.codeResult || !data.codeResult.code) return;
    const code = String(data.codeResult.code).replace(/[-\s]/g, '').trim();

    // 日本の書籍の2段目（価格・Cコード: 192で始まる13桁）は無視してISBNを待つ
    if (/^192\d{10}$/.test(code)) {
      return;
    }

    // ISBN-13 (978/979) または 10〜13桁の英数字(末尾X許容)を受け付け
    if (!/^(97[89]\d{10}|\d{9}[\dX]|\d{13})$/i.test(code)) {
      return;
    }

    this.stop();
    if (this.onDetectedCallback) {
      this.onDetectedCallback(code.toUpperCase());
    }
  }
}
