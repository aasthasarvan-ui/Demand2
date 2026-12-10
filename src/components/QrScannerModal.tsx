import React, { useCallback, useEffect, useRef, useState } from 'react';
import jsQR from 'jsqr';
import { Camera, CameraOff, ImagePlus, QrCode, ScanLine, X } from 'lucide-react';
import { DecodedQrDemand, decodeQrDemandToken } from '../utils/demandQr';

interface QrScannerModalProps {
  open: boolean;
  onClose: () => void;
  onDecoded: (decoded: DecodedQrDemand) => void;
}

export const QrScannerModal: React.FC<QrScannerModalProps> = ({ open, onClose, onDecoded }) => {
  const videoRef = useRef<HTMLVideoElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const streamRef = useRef<MediaStream | null>(null);
  const rafRef = useRef<number | null>(null);
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [cameraActive, setCameraActive] = useState(false);
  const [cameraStarting, setCameraStarting] = useState(false);
  const [cameraError, setCameraError] = useState<string | null>(null);
  const [pasteText, setPasteText] = useState('');
  const [decodeBusy, setDecodeBusy] = useState(false);
  const [decodeError, setDecodeError] = useState<string | null>(null);

  const stopCamera = useCallback(() => {
    if (rafRef.current !== null) {
      cancelAnimationFrame(rafRef.current);
      rafRef.current = null;
    }
    if (streamRef.current) {
      streamRef.current.getTracks().forEach((track) => track.stop());
      streamRef.current = null;
    }
    if (videoRef.current) {
      videoRef.current.srcObject = null;
    }
    setCameraActive(false);
    setCameraStarting(false);
  }, []);

  const processQrString = useCallback(
    async (rawText: string): Promise<boolean> => {
      const clean = rawText.trim();
      if (!clean) return false;
      setDecodeBusy(true);
      setDecodeError(null);
      try {
        const decoded = await decodeQrDemandToken(clean);
        if (!decoded) {
          setDecodeError('Yeh valid GaadiDispatch Demand QR nahi hai.');
          return false;
        }
        stopCamera();
        onDecoded(decoded);
        return true;
      } catch {
        setDecodeError('QR decode karne me dikkat aayi.');
        return false;
      } finally {
        setDecodeBusy(false);
      }
    },
    [onDecoded, stopCamera]
  );

  const startCamera = useCallback(async () => {
    if (typeof window !== 'undefined' && window.location.protocol === 'file:') {
      setCameraError(
        'Browser security ki wajah se local file:// .html me live webcam blocked rahta hai. Niche Upload QR Image ya Paste Link 100% offline kaam karta hai.'
      );
      return;
    }
    if (typeof navigator === 'undefined' || !navigator.mediaDevices?.getUserMedia) {
      setCameraError('Is browser/device me live camera support nahi hai. Niche QR Image upload ya link paste karein.');
      return;
    }
    stopCamera();
    setCameraError(null);
    setDecodeError(null);
    setCameraStarting(true);

    try {
      const stream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: { ideal: 'environment' } },
        audio: false,
      });
      streamRef.current = stream;
      if (videoRef.current) {
        videoRef.current.srcObject = stream;
        await videoRef.current.play();
      }
      setCameraActive(true);
      setCameraStarting(false);

      let scanningLock = false;
      const tick = () => {
        const video = videoRef.current;
        const canvas = canvasRef.current;
        if (!video || !canvas || !streamRef.current) return;

        if (video.readyState >= 2 && video.videoWidth > 0 && video.videoHeight > 0 && !scanningLock) {
          const w = video.videoWidth;
          const h = video.videoHeight;
          if (canvas.width !== w) canvas.width = w;
          if (canvas.height !== h) canvas.height = h;
          const ctx = canvas.getContext('2d', { willReadFrequently: true });
          if (ctx) {
            ctx.drawImage(video, 0, 0, w, h);
            const imageData = ctx.getImageData(0, 0, w, h);
            const code = jsQR(imageData.data, w, h, { inversionAttempts: 'dontInvert' });
            if (code?.data) {
              scanningLock = true;
              void processQrString(code.data).then((ok) => {
                if (!ok) {
                  setTimeout(() => {
                    scanningLock = false;
                  }, 1200);
                }
              });
            }
          }
        }
        if (streamRef.current) {
          rafRef.current = requestAnimationFrame(tick);
        }
      };
      rafRef.current = requestAnimationFrame(tick);
    } catch (err) {
      setCameraStarting(false);
      setCameraActive(false);
      setCameraError(
        err instanceof Error && err.name === 'NotAllowedError'
          ? 'Camera permission denied. Browser settings me camera allow karein, ya niche QR PNG image upload karein.'
          : 'Camera start nahi ho paya. Niche QR PNG image upload ya link paste karein.'
      );
    }
  }, [processQrString, stopCamera]);

  useEffect(() => {
    if (!open) {
      stopCamera();
      setPasteText('');
      setDecodeError(null);
      setCameraError(null);
    }
    return () => {
      stopCamera();
    };
  }, [open, stopCamera]);

  const handleImageUpload = async (file: File | undefined) => {
    if (!file) return;
    setDecodeError(null);
    setDecodeBusy(true);
    try {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.src = url;
      await new Promise<void>((resolve, reject) => {
        img.onload = () => resolve();
        img.onerror = () => reject(new Error('Image load failed'));
      });
      URL.revokeObjectURL(url);

      const canvas = document.createElement('canvas');
      canvas.width = img.width;
      canvas.height = img.height;
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      if (!ctx) throw new Error('Canvas unavailable');
      ctx.drawImage(img, 0, 0);
      const imgData = ctx.getImageData(0, 0, img.width, img.height);
      const result = jsQR(imgData.data, img.width, img.height, { inversionAttempts: 'attemptBoth' });
      if (!result?.data) {
        setDecodeError('Is image me koi scannable Demand QR code detect nahi hua.');
        setDecodeBusy(false);
        return;
      }
      await processQrString(result.data);
    } catch {
      setDecodeError('QR image scan nahi ho payi.');
      setDecodeBusy(false);
    }
  };

  if (!open) return null;

  return (
    <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-[2px] flex items-center justify-center p-4">
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-md max-h-[92vh] flex flex-col overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50 flex items-center justify-between gap-2 shrink-0">
          <div className="flex items-center gap-2">
            <ScanLine className="w-4 h-4 text-blue-700" />
            <h2 className="text-sm font-semibold text-slate-900">
              In-App Demand QR Scanner (Gate &amp; Desk)
            </h2>
          </div>
          <button
            type="button"
            onClick={() => {
              stopCamera();
              onClose();
            }}
            className="p-1 text-slate-500 hover:text-slate-900 rounded"
            aria-label="Close QR Scanner"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="p-5 overflow-y-auto flex-1 space-y-4 text-xs">
          {/* Camera Preview Box */}
          <div className="border-2 border-dashed border-slate-300 rounded-xl overflow-hidden bg-slate-950 relative min-h-[210px] flex items-center justify-center">
            <video
              ref={videoRef}
              playsInline
              muted
              className={`w-full max-h-60 object-cover ${cameraActive ? 'block' : 'hidden'}`}
            />
            <canvas ref={canvasRef} className="hidden" />
            {cameraActive && (
              <div className="absolute inset-0 pointer-events-none flex items-center justify-center">
                <div className="w-40 h-40 border-2 border-emerald-400 rounded-xl shadow-[0_0_0_9999px_rgba(15,23,42,0.38)]" />
              </div>
            )}
            {!cameraActive && (
              <div className="p-5 text-center text-slate-300 space-y-2.5">
                <QrCode className="w-10 h-10 mx-auto text-slate-400" />
                <div className="text-xs font-medium text-slate-200">
                  {cameraStarting
                    ? 'Camera start ho raha hai…'
                    : 'Demand QR Card / Challan ko camera se scan karein'}
                </div>
                <button
                  type="button"
                  disabled={cameraStarting}
                  onClick={() => void startCamera()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-blue-600 hover:bg-blue-700 rounded-md disabled:opacity-50"
                >
                  <Camera className="w-3.5 h-3.5" />
                  {cameraStarting ? 'Starting Camera…' : 'Start Camera Scanner'}
                </button>
              </div>
            )}
          </div>

          {cameraActive && (
            <div className="flex items-center justify-between bg-emerald-50 border border-emerald-200 rounded-md px-3 py-2">
              <span className="text-[11px] font-medium text-emerald-800">
                Camera live — QR code ko green box ke saamne rakhein
              </span>
              <button
                type="button"
                onClick={stopCamera}
                className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold text-slate-700 bg-white border border-slate-300 rounded hover:bg-slate-100"
              >
                <CameraOff className="w-3 h-3" />
                Stop
              </button>
            </div>
          )}

          {cameraError && (
            <div className="p-2.5 bg-amber-50 border border-amber-200 rounded-md text-[11px] text-amber-900">
              {cameraError}
            </div>
          )}

          {/* Upload QR Image Fallback */}
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 flex items-center justify-between gap-2">
            <div>
              <div className="font-semibold text-slate-800">QR Card PNG / Photo Upload</div>
              <div className="text-[11px] text-slate-500">
                Saved QR Card ya WhatsApp photo se bhi scan karein
              </div>
            </div>
            <input
              ref={fileInputRef}
              type="file"
              accept="image/*"
              className="hidden"
              onChange={(e) => {
                const file = e.target.files?.[0];
                e.target.value = '';
                void handleImageUpload(file);
              }}
            />
            <button
              type="button"
              disabled={decodeBusy}
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 font-semibold text-slate-800 bg-white border border-slate-300 hover:bg-slate-100 rounded-md shrink-0"
            >
              <ImagePlus className="w-3.5 h-3.5 text-blue-700" />
              Scan Image
            </button>
          </div>

          {/* 2D Scanner Gun / Paste Link */}
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-2">
            <div className="font-semibold text-slate-800">
              2D USB Scanner / Paste QR Link
            </div>
            <div className="flex gap-2">
              <input
                type="text"
                value={pasteText}
                onChange={(e) => setPasteText(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') void processQrString(pasteText);
                }}
                placeholder="Paste ?qrd=... or z_... token"
                className="flex-1 px-2.5 py-1.5 text-xs font-mono-num bg-white border border-slate-300 rounded focus:outline-none focus:ring-2 focus:ring-blue-600"
              />
              <button
                type="button"
                disabled={decodeBusy}
                onClick={() => void processQrString(pasteText)}
                className="px-3 py-1.5 font-semibold text-white bg-slate-900 hover:bg-slate-800 rounded disabled:opacity-50"
              >
                {decodeBusy ? 'Decoding…' : 'Open'}
              </button>
            </div>
          </div>

          {decodeError && (
            <div className="p-2.5 bg-rose-50 border border-rose-200 rounded-md text-[11px] font-medium text-rose-800">
              {decodeError}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
