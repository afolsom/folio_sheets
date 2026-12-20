import { Download, Share, X, WifiOff } from 'lucide-react';
import React, { useState } from 'react';
import { useOnlineStatus, usePWAInstall } from '../hooks/usePWAInstall';

export const PWAInstallButton: React.FC = () => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showGuide, setShowGuide] = useState(false);

  // Hide when already running as an installed standalone desktop/mobile app
  if (isInstalled) {
    return null;
  }

  const handleClick = async () => {
    if (isInstallable) {
      await install();
      return;
    }
    setShowGuide(true);
  };

  return (
    <>
      <button
        type="button"
        onClick={handleClick}
        className="inline-flex items-center gap-1.5 rounded-lg bg-[#0D6E52] px-3 py-1.5 text-xs font-semibold text-white transition-colors hover:bg-[#0A5842] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-[#0D6E52] whitespace-nowrap shrink-0 min-h-[34px] cursor-pointer"
        title="Install FolioSheets for offline use"
      >
        <Download className="h-3.5 w-3.5 shrink-0" />
        <span>Install</span>
      </button>

      {showGuide && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/40 backdrop-blur-[2px] p-4"
          onClick={() => setShowGuide(false)}
        >
          <div
            className="w-full max-w-md rounded-xl bg-white p-6 shadow-xl border border-slate-200"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-4">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  {isIOS ? 'Install on iPhone or iPad' : 'Install FolioSheets'}
                </h3>
                <p className="mt-1 text-sm text-slate-500">
                  Use FolioSheets offline as a standalone app with no sign-in required.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowGuide(false)}
                className="rounded-lg p-1.5 text-slate-400 hover:bg-slate-100 hover:text-slate-700 cursor-pointer"
                aria-label="Close"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            {isIOS ? (
              <ol className="mt-4 space-y-2.5 text-sm text-slate-700 list-decimal list-inside">
                <li>
                  Tap the <span className="inline-flex items-center gap-1 font-semibold"><Share className="h-3.5 w-3.5 inline" /> Share</span> button in Safari.
                </li>
                <li>
                  Scroll down and tap <span className="font-semibold">Add to Home Screen</span>.
                </li>
                <li>
                  Tap <span className="font-semibold">Add</span> to launch FolioSheets offline.
                </li>
              </ol>
            ) : (
              <div className="mt-4 space-y-3 text-sm text-slate-700">
                <p>
                  <span className="font-semibold text-slate-900">Chrome or Edge (Desktop):</span>{' '}
                  Open the browser menu or click the install icon in the right side of the address bar, then choose <span className="font-semibold">Install FolioSheets</span>.
                </p>
                <p>
                  <span className="font-semibold text-slate-900">Safari (Mac):</span>{' '}
                  Click <span className="font-semibold">File → Add to Dock</span>.
                </p>
                <p className="text-xs text-slate-500">
                  If you are viewing inside an embedded preview frame, open the published URL directly in its own browser tab to enable one-click installation.
                </p>
              </div>
            )}

            <button
              type="button"
              onClick={() => setShowGuide(false)}
              className="mt-5 w-full rounded-lg bg-slate-900 py-2 text-sm font-medium text-white hover:bg-slate-800 transition-colors cursor-pointer"
            >
              Got it
            </button>
          </div>
        </div>
      )}
    </>
  );
};

export const OfflineIndicator: React.FC = () => {
  const isOnline = useOnlineStatus();
  if (isOnline) return null;

  return (
    <div className="fixed bottom-16 right-4 md:bottom-10 z-40 flex items-center gap-2 rounded-lg bg-amber-600 px-3 py-1.5 text-xs font-medium text-white shadow-md">
      <WifiOff className="h-3.5 w-3.5 shrink-0" />
      <span>Offline mode · Changes save locally</span>
    </div>
  );
};
