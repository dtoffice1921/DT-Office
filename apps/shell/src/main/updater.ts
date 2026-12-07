import { readFileSync } from 'node:fs'
import { rm, writeFile } from 'node:fs/promises'
import path from 'node:path'
import { app, dialog, shell } from 'electron'
import type { BrowserWindow } from 'electron'
import { autoUpdater, CancellationToken } from 'electron-updater'
import {
  isAllowedUpdateDownloadUrl,
  isSquirrelSignatureError,
  isStrictlyNewerVersion,
  MAX_UPDATE_ARCHIVE_BYTES,
  prepareAndInstallMacZipUpdate,
  resolveDownloadedUpdateFile,
  resolveFeedAssetUrl,
  UPDATE_PUBLIC_KEYS,
  verifySignedUpdateArtifact,
} from './mac-zip-updater'
import { installResumeDownload } from './update-resume'
import type { UpdateInfo } from 'electron-updater'
import { createI18n, getUiLang, htmlLang, type Lang } from '@dtoffice/i18n'
import type {
  UpdateChannel,
  UpdateCheckResult,
  UpdatePhase,
  UpdateUiState,
  UpdateUiStrings,
} from '../shared/update-api'
import {
  clearUpdateState,
  closeUpdateWindow,
  isUpdateWindowOpen,
  pushUpdateState,
  setManualCheckHandler,
  setOpenDownloadFallback,
  setUpdateParentWindow,
  showUpdateWindow,
  syncUpdateState,
} from './update-window'

/**
 * Full-package auto-update over the generic provider (Azure CDN).
 *
 * The release pipeline publishes `latest.yml` + the versioned installer to
 * the update channel prefix (production builds only). The packaged app reads
 * that URL from resources/app-update.yml, which electron-builder bakes in
 * from the `publish` config in apps/shell/electron-builder.cjs — the URL
 * itself is injected at build time via the DTOFFICE_UPDATE_URL env var and
 * is intentionally not committed to the repo.
 *
 * UX is the strong-guidance modal card (update-window.ts), not a native
 * dialog. Windows updates through the NSIS installer (latest.yml); macOS
 * through the zip target (latest-mac.yml); Linux through the AppImage
 * target (latest-linux.yml) — all published by the internal release
 * pipeline. On Linux only AppImage runs self-update (electron-updater
 * replaces the .AppImage file in place, no root needed); deb installs have
 * no updater — users upgrade via `apt install ./<new>.deb`.
 *
 * Dev preview: DTOFFICE_FAKE_UPDATE=<version> in an unpacked run opens the
 * window with a simulated download so the UI can be exercised end to end.
 */

const tUpd = createI18n({
  zh: {
    updTitle: '软件更新',
    updHeadline: '发现新版本',
    updDesc: '新版本包含性能改进与问题修复，建议立即更新。',
    updDownload: '立即更新',
    updLater: '最小化',
    updInstall: '立即重启安装',
    updDownloading: '正在下载更新…',
    updFailed: '更新下载失败，请检查网络后重试。',
    updRetry: '重试',
    updManual: '自动更新失败，请从下载页面获取最新版本并手动安装。',
    updUpToDate: '已是最新版本（{version}）。',
    updCheckFailed: '无法检查更新，请检查网络后重试。',
    updOpenDownload: '前往下载页面',
  },
  en: {
    updTitle: 'Software Update',
    updHeadline: 'A new version is available',
    updDesc:
      'This update includes performance improvements and bug fixes. We recommend updating now.',
    updDownload: 'Update Now',
    updLater: 'Minimize',
    updInstall: 'Restart & Install',
    updDownloading: 'Downloading update…',
    updFailed: 'Update download failed. Check your network and try again.',
    updRetry: 'Retry',
    updManual:
      'Automatic update failed. Please get the latest version from the download page and install it manually.',
    updUpToDate: "You're up to date (version {version}).",
    updCheckFailed: "Couldn't check for updates. Check your network and try again.",
    updOpenDownload: 'Open Download Page',
  },
  vi: {
    updTitle: 'Cập nhật phần mềm',
    updHeadline: 'Đã có phiên bản mới',
    updDesc:
      'Bản cập nhật này bao gồm các cải tiến hiệu suất và sửa lỗi. Chúng tôi khuyên bạn nên cập nhật ngay bây giờ.',
    updDownload: 'Cập nhật ngay',
    updLater: 'Thu nhỏ',
    updInstall: 'Khởi động lại & Cài đặt',
    updDownloading: 'Đang tải xuống bản cập nhật…',
    updFailed: 'Tải xuống bản cập nhật thất bại. Kiểm tra mạng của bạn và thử lại.',
    updRetry: 'Thử lại',
    updManual:
      'Cập nhật tự động thất bại. Vui lòng lấy phiên bản mới nhất từ trang tải xuống và cài đặt thủ công.',
    updUpToDate: 'Bạn đang sử dụng phiên bản mới nhất (phiên bản {version}).',
    updCheckFailed: 'Không thể kiểm tra bản cập nhật. Kiểm tra mạng của bạn và thử lại.',
    updOpenDownload: 'Mở trang tải xuống',
  },
  tr: {
    updTitle: 'Yazılım Güncellemesi',
    updHeadline: 'Yeni bir sürüm mevcut',
    updDesc:
      'Bu güncelleme performans iyileştirmeleri ve hata düzeltmeleri içerir. Şimdi güncellemenizi öneririz.',
    updDownload: 'Şimdi Güncelle',
    updLater: 'Simge Durumuna Küçült',
    updInstall: 'Yeniden Başlat ve Yükle',
    updDownloading: 'Güncelleme indiriliyor…',
    updFailed: 'Güncelleme indirilemedi. Ağ bağlantınızı kontrol edip yeniden deneyin.',
    updRetry: 'Yeniden Dene',
    updManual:
      'Otomatik güncelleme başarısız oldu. Lütfen en son sürümü indirme sayfasından alıp elle yükleyin.',
    updUpToDate: 'Güncel sürümü kullanıyorsunuz (sürüm {version}).',
    updCheckFailed: 'Güncellemeler denetlenemedi. Ağ bağlantınızı kontrol edip yeniden deneyin.',
    updOpenDownload: 'İndirme Sayfasını Aç',
  },
  ja: {
    updTitle: 'ソフトウェアアップデート',
    updHeadline: '新しいバージョンがあります',
    updDesc:
      'このアップデートにはパフォーマンス改善とバグ修正が含まれます。今すぐの更新をおすすめします。',
    updDownload: '今すぐ更新',
    updLater: '最小化',
    updInstall: '再起動してインストール',
    updDownloading: 'アップデートをダウンロード中…',
    updFailed: 'ダウンロードに失敗しました。ネットワークを確認して再試行してください。',
    updRetry: '再試行',
    updManual:
      '自動更新に失敗しました。ダウンロードページから最新バージョンを取得して手動でインストールしてください。',
    updUpToDate: '最新の状態です（バージョン {version}）。',
    updCheckFailed: '更新を確認できませんでした。ネットワークを確認して再試行してください。',
    updOpenDownload: 'ダウンロードページを開く',
  },
  ko: {
    updTitle: '소프트웨어 업데이트',
    updHeadline: '새 버전이 있습니다',
    updDesc:
      '이 업데이트에는 성능 개선과 버그 수정이 포함되어 있습니다. 지금 업데이트하는 것을 권장합니다.',
    updDownload: '지금 업데이트',
    updLater: '최소화',
    updInstall: '다시 시작 및 설치',
    updDownloading: '업데이트 다운로드 중…',
    updFailed: '업데이트 다운로드에 실패했습니다. 네트워크를 확인한 후 다시 시도하세요.',
    updRetry: '다시 시도',
    updManual:
      '자동 업데이트에 실패했습니다. 다운로드 페이지에서 최신 버전을 받아 직접 설치해 주세요.',
    updUpToDate: '최신 버전입니다 (버전 {version}).',
    updCheckFailed: '업데이트를 확인할 수 없습니다. 네트워크를 확인한 후 다시 시도하세요.',
    updOpenDownload: '다운로드 페이지 열기',
  },
  fr: {
    updTitle: 'Mise à jour logicielle',
    updHeadline: 'Une nouvelle version est disponible',
    updDesc:
      'Cette mise à jour apporte des améliorations de performances et des corrections de bogues. Nous vous recommandons de mettre à jour maintenant.',
    updDownload: 'Mettre à jour',
    updLater: 'Réduire',
    updInstall: 'Redémarrer et installer',
    updDownloading: 'Téléchargement de la mise à jour…',
    updFailed: 'Échec du téléchargement. Vérifiez votre réseau et réessayez.',
    updRetry: 'Réessayer',
    updManual:
      'La mise à jour automatique a échoué. Téléchargez la dernière version depuis la page de téléchargement et installez-la manuellement.',
    updUpToDate: 'Vous êtes à jour (version {version}).',
    updCheckFailed:
      'Impossible de rechercher les mises à jour. Vérifiez votre réseau et réessayez.',
    updOpenDownload: 'Ouvrir la page de téléchargement',
  },
  de: {
    updTitle: 'Softwareaktualisierung',
    updHeadline: 'Eine neue Version ist verfügbar',
    updDesc:
      'Dieses Update enthält Leistungsverbesserungen und Fehlerbehebungen. Wir empfehlen, jetzt zu aktualisieren.',
    updDownload: 'Jetzt aktualisieren',
    updLater: 'Minimieren',
    updInstall: 'Neu starten und installieren',
    updDownloading: 'Update wird heruntergeladen…',
    updFailed:
      'Download fehlgeschlagen. Prüfen Sie Ihre Netzwerkverbindung und versuchen Sie es erneut.',
    updRetry: 'Erneut versuchen',
    updManual:
      'Automatisches Update fehlgeschlagen. Laden Sie die neueste Version von der Download-Seite herunter und installieren Sie sie manuell.',
    updUpToDate: 'Sie sind auf dem neuesten Stand (Version {version}).',
    updCheckFailed:
      'Updates konnten nicht geprüft werden. Prüfen Sie Ihre Netzwerkverbindung und versuchen Sie es erneut.',
    updOpenDownload: 'Download-Seite öffnen',
  },
  es: {
    updTitle: 'Actualización de software',
    updHeadline: 'Hay una nueva versión disponible',
    updDesc:
      'Esta actualización incluye mejoras de rendimiento y correcciones de errores. Recomendamos actualizar ahora.',
    updDownload: 'Actualizar ahora',
    updLater: 'Minimizar',
    updInstall: 'Reiniciar e instalar',
    updDownloading: 'Descargando la actualización…',
    updFailed: 'Error al descargar. Compruebe su red e inténtelo de nuevo.',
    updRetry: 'Reintentar',
    updManual:
      'La actualización automática falló. Descargue la última versión desde la página de descargas e instálela manualmente.',
    updUpToDate: 'Está actualizado (versión {version}).',
    updCheckFailed: 'No se pudo buscar actualizaciones. Compruebe su red e inténtelo de nuevo.',
    updOpenDownload: 'Abrir página de descargas',
  },
  th: {
    updTitle: 'อัปเดตซอฟต์แวร์',
    updHeadline: 'มีเวอร์ชันใหม่พร้อมใช้งาน',
    updDesc: 'การอัปเดตนี้มีการปรับปรุงประสิทธิภาพและแก้ไขข้อบกพร่อง แนะนำให้อัปเดตทันที',
    updDownload: 'อัปเดตเลย',
    updLater: 'ย่อเก็บ',
    updInstall: 'รีสตาร์ทและติดตั้ง',
    updDownloading: 'กำลังดาวน์โหลดอัปเดต…',
    updFailed: 'ดาวน์โหลดไม่สำเร็จ โปรดตรวจสอบเครือข่ายแล้วลองอีกครั้ง',
    updRetry: 'ลองอีกครั้ง',
    updManual:
      'การอัปเดตอัตโนมัติล้มเหลว โปรดดาวน์โหลดเวอร์ชันล่าสุดจากหน้าดาวน์โหลดแล้วติดตั้งด้วยตนเอง',
    updUpToDate: 'คุณใช้เวอร์ชันล่าสุดแล้ว (เวอร์ชัน {version})',
    updCheckFailed: 'ไม่สามารถตรวจหาการอัปเดตได้ โปรดตรวจสอบเครือข่ายแล้วลองอีกครั้ง',
    updOpenDownload: 'เปิดหน้าดาวน์โหลด',
  },
  id: {
    updTitle: 'Pembaruan Perangkat Lunak',
    updHeadline: 'Versi baru tersedia',
    updDesc:
      'Pembaruan ini mencakup peningkatan kinerja dan perbaikan bug. Kami menyarankan untuk memperbarui sekarang.',
    updDownload: 'Perbarui Sekarang',
    updLater: 'Minimalkan',
    updInstall: 'Mulai Ulang & Pasang',
    updDownloading: 'Mengunduh pembaruan…',
    updFailed: 'Unduhan gagal. Periksa jaringan Anda dan coba lagi.',
    updRetry: 'Coba Lagi',
    updManual:
      'Pembaruan otomatis gagal. Silakan unduh versi terbaru dari halaman unduhan dan pasang secara manual.',
    updUpToDate: 'Sudah versi terbaru (versi {version}).',
    updCheckFailed: 'Tidak dapat memeriksa pembaruan. Periksa jaringan Anda dan coba lagi.',
    updOpenDownload: 'Buka Halaman Unduhan',
  },
  ru: {
    updTitle: 'Обновление программы',
    updHeadline: 'Доступна новая версия',
    updDesc:
      'Это обновление содержит улучшения производительности и исправления ошибок. Рекомендуем обновиться сейчас.',
    updDownload: 'Обновить сейчас',
    updLater: 'Свернуть',
    updInstall: 'Перезапустить и установить',
    updDownloading: 'Загрузка обновления…',
    updFailed: 'Не удалось загрузить обновление. Проверьте сеть и повторите попытку.',
    updRetry: 'Повторить',
    updManual:
      'Автоматическое обновление не удалось. Скачайте последнюю версию со страницы загрузки и установите её вручную.',
    updUpToDate: 'У вас последняя версия ({version}).',
    updCheckFailed: 'Не удалось проверить обновления. Проверьте сеть и повторите попытку.',
    updOpenDownload: 'Открыть страницу загрузки',
  },
  ar: {
    updTitle: 'تحديث البرنامج',
    updHeadline: 'يتوفر إصدار جديد',
    updDesc: 'يتضمن هذا التحديث تحسينات في الأداء وإصلاحات للأخطاء. نوصي بالتحديث الآن.',
    updDownload: 'التحديث الآن',
    updLater: 'تصغير',
    updInstall: 'إعادة التشغيل والتثبيت',
    updDownloading: 'جارٍ تنزيل التحديث…',
    updFailed: 'فشل تنزيل التحديث. تحقق من الشبكة وحاول مرة أخرى.',
    updRetry: 'إعادة المحاولة',
    updManual: 'فشل التحديث التلقائي. يرجى تنزيل أحدث إصدار من صفحة التنزيل وتثبيته يدويًا.',
    updUpToDate: 'أنت على أحدث إصدار (الإصدار {version}).',
    updCheckFailed: 'تعذر التحقق من التحديثات. تحقق من الشبكة وحاول مرة أخرى.',
    updOpenDownload: 'فتح صفحة التنزيل',
  },
  pt: {
    updTitle: 'Atualização de Software',
    updHeadline: 'Uma nova versão está disponível',
    updDesc:
      'Esta atualização inclui melhorias de desempenho e correções de erros. Recomendamos atualizar agora.',
    updDownload: 'Atualizar agora',
    updLater: 'Minimizar',
    updInstall: 'Reiniciar e instalar',
    updDownloading: 'Baixando a atualização…',
    updFailed: 'Falha no download. Verifique sua rede e tente novamente.',
    updRetry: 'Tentar novamente',
    updManual:
      'A atualização automática falhou. Baixe a versão mais recente na página de download e instale manualmente.',
    updUpToDate: 'Você está atualizado (versão {version}).',
    updCheckFailed: 'Não foi possível procurar atualizações. Verifique sua rede e tente novamente.',
    updOpenDownload: 'Abrir página de download',
  },
  it: {
    updTitle: 'Aggiornamento software',
    updHeadline: 'È disponibile una nuova versione',
    updDesc:
      'Questo aggiornamento include miglioramenti delle prestazioni e correzioni di bug. Consigliamo di aggiornare subito.',
    updDownload: 'Aggiorna ora',
    updLater: 'Riduci a icona',
    updInstall: 'Riavvia e installa',
    updDownloading: "Download dell'aggiornamento…",
    updFailed: 'Download non riuscito. Controlla la rete e riprova.',
    updRetry: 'Riprova',
    updManual:
      "Aggiornamento automatico non riuscito. Scarica l'ultima versione dalla pagina di download e installala manualmente.",
    updUpToDate: 'Sei aggiornato (versione {version}).',
    updCheckFailed: 'Impossibile controllare gli aggiornamenti. Verifica la rete e riprova.',
    updOpenDownload: 'Apri pagina di download',
  },
  pl: {
    updTitle: 'Aktualizacja oprogramowania',
    updHeadline: 'Dostępna jest nowa wersja',
    updDesc:
      'Ta aktualizacja zawiera ulepszenia wydajności i poprawki błędów. Zalecamy aktualizację teraz.',
    updDownload: 'Aktualizuj teraz',
    updLater: 'Zminimalizuj',
    updInstall: 'Uruchom ponownie i zainstaluj',
    updDownloading: 'Pobieranie aktualizacji…',
    updFailed: 'Pobieranie nie powiodło się. Sprawdź sieć i spróbuj ponownie.',
    updRetry: 'Spróbuj ponownie',
    updManual:
      'Automatyczna aktualizacja nie powiodła się. Pobierz najnowszą wersję ze strony pobierania i zainstaluj ją ręcznie.',
    updUpToDate: 'Masz aktualną wersję ({version}).',
    updCheckFailed: 'Nie udało się sprawdzić aktualizacji. Sprawdź sieć i spróbuj ponownie.',
    updOpenDownload: 'Otwórz stronę pobierania',
  },
  cs: {
    updTitle: 'Aktualizace softwaru',
    updHeadline: 'Je k dispozici nová verze',
    updDesc:
      'Tato aktualizace obsahuje vylepšení výkonu a opravy chyb. Doporučujeme aktualizovat hned.',
    updDownload: 'Aktualizovat nyní',
    updLater: 'Minimalizovat',
    updInstall: 'Restartovat a nainstalovat',
    updDownloading: 'Stahování aktualizace…',
    updFailed: 'Stažení aktualizace se nezdařilo. Zkontrolujte síť a zkuste to znovu.',
    updRetry: 'Zkusit znovu',
    updManual:
      'Automatická aktualizace se nezdařila. Stáhněte si nejnovější verzi ze stránky pro stažení a nainstalujte ji ručně.',
    updUpToDate: 'Máte aktuální verzi ({version}).',
    updCheckFailed: 'Aktualizace se nepodařilo zkontrolovat. Zkontrolujte síť a zkuste to znovu.',
    updOpenDownload: 'Otevřít stránku pro stažení',
  },
  nl: {
    updTitle: 'Software-update',
    updHeadline: 'Er is een nieuwe versie beschikbaar',
    updDesc:
      'Deze update bevat prestatieverbeteringen en foutoplossingen. We raden aan nu bij te werken.',
    updDownload: 'Nu bijwerken',
    updLater: 'Minimaliseren',
    updInstall: 'Opnieuw starten en installeren',
    updDownloading: 'Update wordt gedownload…',
    updFailed: 'Download mislukt. Controleer uw netwerk en probeer het opnieuw.',
    updRetry: 'Opnieuw proberen',
    updManual:
      'Automatische update mislukt. Download de nieuwste versie via de downloadpagina en installeer deze handmatig.',
    updUpToDate: 'U bent up-to-date (versie {version}).',
    updCheckFailed:
      'Kan niet controleren op updates. Controleer uw netwerk en probeer het opnieuw.',
    updOpenDownload: 'Downloadpagina openen',
  },
  ms: {
    updTitle: 'Kemas Kini Perisian',
    updHeadline: 'Versi baharu tersedia',
    updDesc:
      'Kemas kini ini merangkumi penambahbaikan prestasi dan pembetulan pepijat. Kami syorkan kemas kini sekarang.',
    updDownload: 'Kemas Kini Sekarang',
    updLater: 'Minimumkan',
    updInstall: 'Mula Semula & Pasang',
    updDownloading: 'Memuat turun kemas kini…',
    updFailed: 'Muat turun gagal. Semak rangkaian anda dan cuba lagi.',
    updRetry: 'Cuba Lagi',
    updManual:
      'Kemas kini automatik gagal. Sila muat turun versi terkini dari halaman muat turun dan pasang secara manual.',
    updUpToDate: 'Anda menggunakan versi terkini (versi {version}).',
    updCheckFailed: 'Tidak dapat menyemak kemas kini. Semak rangkaian anda dan cuba lagi.',
    updOpenDownload: 'Buka Halaman Muat Turun',
  },
  he: {
    updTitle: 'עדכון תוכנה',
    updHeadline: 'גרסה חדשה זמינה',
    updDesc: 'עדכון זה כולל שיפורי ביצועים ותיקוני באגים. מומלץ לעדכן עכשיו.',
    updDownload: 'עדכן עכשיו',
    updLater: 'מזער',
    updInstall: 'הפעל מחדש והתקן',
    updDownloading: 'מוריד את העדכון…',
    updFailed: 'ההורדה נכשלה. בדוק את הרשת ונסה שוב.',
    updRetry: 'נסה שוב',
    updManual: 'העדכון האוטומטי נכשל. הורד את הגרסה העדכנית מדף ההורדות והתקן אותה ידנית.',
    updUpToDate: 'הגרסה שלך עדכנית (גרסה {version}).',
    updCheckFailed: 'לא ניתן לבדוק עדכונים. בדקו את הרשת ונסו שוב.',
    updOpenDownload: 'פתח את דף ההורדות',
  },
  hi: {
    updTitle: 'सॉफ़्टवेयर अपडेट',
    updHeadline: 'नया संस्करण उपलब्ध है',
    updDesc:
      'इस अपडेट में प्रदर्शन सुधार और बग फ़िक्स शामिल हैं। हम अभी अपडेट करने की सलाह देते हैं।',
    updDownload: 'अभी अपडेट करें',
    updLater: 'छोटा करें',
    updInstall: 'पुनरारंभ करें और इंस्टॉल करें',
    updDownloading: 'अपडेट डाउनलोड हो रहा है…',
    updFailed: 'डाउनलोड विफल रहा। अपना नेटवर्क जाँचें और पुनः प्रयास करें।',
    updRetry: 'पुनः प्रयास करें',
    updManual:
      'स्वचालित अपडेट विफल रहा। कृपया डाउनलोड पृष्ठ से नवीनतम संस्करण प्राप्त करें और मैन्युअल रूप से इंस्टॉल करें।',
    updUpToDate: 'आप अपडेटेड हैं (संस्करण {version}).',
    updCheckFailed: 'अपडेट जांच नहीं हो सकी। अपना नेटवर्क जांचें और फिर से प्रयास करें।',
    updOpenDownload: 'डाउनलोड पृष्ठ खोलें',
  },
  'zh-TW': {
    updTitle: '軟體更新',
    updHeadline: '發現新版本',
    updDesc: '新版本包含效能改進與問題修復，建議立即更新。',
    updDownload: '立即更新',
    updLater: '最小化',
    updInstall: '立即重新啟動安裝',
    updDownloading: '正在下載更新…',
    updFailed: '更新下載失敗，請檢查網路後重試。',
    updRetry: '重試',
    updManual: '自動更新失敗，請從下載頁面取得最新版本並手動安裝。',
    updUpToDate: '已是最新版本（{version}）。',
    updCheckFailed: '無法檢查更新，請檢查網路後重試。',
    updOpenDownload: '前往下載頁面',
  },
})

const RECHECK_INTERVAL_MS = 4 * 60 * 60 * 1000

// After this many failed download/apply attempts for the same version the
// dialog stops offering "retry" and guides the user to a manual download
// instead. Covers permanently broken update paths — most importantly a
// code-signing identity (Apple Team ID) change, which Squirrel.Mac rejects
// on every retry while the error looks like a download failure to the user.
const MANUAL_FALLBACK_AFTER = 2
// Fallback GitHub Releases URL when app-update.yml does not specify a custom GitHub owner/repo.
const DEFAULT_DOWNLOAD_PAGE_URL = 'https://github.com/dtoffice1921/DT-Office/releases/latest'

interface AppUpdateConfigInfo {
  provider: string | null
  feedBase: string | null
  releasesBaseUrl: string
  vPrefixedTagName: boolean
}

function readAppUpdateConfig(): AppUpdateConfigInfo {
  try {
    const yml = readFileSync(path.join(process.resourcesPath, 'app-update.yml'), 'utf8')
    const provider = /^provider:\s*['"]?([^'"\s]+)/m.exec(yml)?.[1] ?? null
    const rawUrl = /^url:\s*['"]?([^'"\s]+)/m.exec(yml)?.[1]
    let feedBase: string | null = null
    if (rawUrl) {
      try {
        const parsed = new URL(rawUrl)
        if (parsed.protocol === 'https:' && !parsed.username && !parsed.password) {
          parsed.pathname = `${parsed.pathname.replace(/\/+$/, '')}/`
          parsed.search = ''
          parsed.hash = ''
          feedBase = parsed.toString()
        }
      } catch {
        // ignore invalid feed url
      }
    }
    let releasesBaseUrl = DEFAULT_DOWNLOAD_PAGE_URL
    if (provider === 'github') {
      const owner = /^owner:\s*['"]?([^'"\s]+)/m.exec(yml)?.[1]
      const repo = /^repo:\s*['"]?([^'"\s]+)/m.exec(yml)?.[1]
      if (owner && repo && owner !== 'YOUR_GITHUB_USERNAME' && repo !== 'YOUR_GITHUB_REPO') {
        releasesBaseUrl = `https://github.com/${encodeURIComponent(owner)}/${encodeURIComponent(repo)}/releases/latest`
      }
    }
    const vPrefixRaw = /^vPrefixedTagName:\s*(true|false)/im.exec(yml)?.[1]
    const vPrefixedTagName = vPrefixRaw ? vPrefixRaw.toLowerCase() !== 'false' : true
    return { provider, feedBase, releasesBaseUrl, vPrefixedTagName }
  } catch {
    return {
      provider: null,
      feedBase: null,
      releasesBaseUrl: DEFAULT_DOWNLOAD_PAGE_URL,
      vPrefixedTagName: true,
    }
  }
}

function githubReleasesUrlFromConfig(): string {
  return readAppUpdateConfig().releasesBaseUrl
}

/// Trusted HTTPS base URL baked into resources/app-update.yml. Manual download
/// links are always rebuilt from this base rather than trusting URLs supplied
/// by remotely fetched update metadata.
function updateFeedBaseUrl(): string | null {
  return readAppUpdateConfig().feedBase
}

/// Picks the manual-install artifact for this platform/arch from the update
/// feed's file list: macOS wants the dmg matching process.arch (the zip is
/// Squirrel-only), Windows the NSIS exe matching process.arch (the arm64 one
/// carries an -arm64 suffix, the x64 one no arch), Linux the AppImage. Served feeds may
/// carry either feed-relative names or absolute CDN URLs (mac-release-upload
/// rewrites every url: entry to absolute), but only their basename is used.
/// The final URL is always rebuilt against the trusted baked feed base.
function manualDownloadUrlFor(info: UpdateInfo): string | null {
  const basenames = (info.files ?? []).flatMap((file) => {
    try {
      const pathname = new URL(file.url, 'https://metadata.invalid/').pathname
      const basename = pathname.slice(pathname.lastIndexOf('/') + 1)
      return basename ? [decodeURIComponent(basename)] : []
    } catch {
      return []
    }
  })
  const pick = (match: (basename: string) => boolean): string | null =>
    basenames.find(match) ?? null
  let chosen: string | null
  if (process.platform === 'darwin') {
    const arm =
      pick((name) => name.endsWith('-arm64.dmg')) ?? pick((name) => name.endsWith('-universal.dmg'))
    const x64 = pick((name) => name.endsWith('.dmg') && !/-(arm64|universal)\.dmg$/.test(name))
    chosen = process.arch === 'arm64' ? (arm ?? x64) : (x64 ?? arm)
  } else if (process.platform === 'win32') {
    const arm = pick((name) => name.endsWith('-arm64.exe'))
    const x64 = pick((name) => name.endsWith('.exe') && !name.endsWith('-arm64.exe'))
    chosen = process.arch === 'arm64' ? (arm ?? x64) : (x64 ?? arm)
  } else {
    chosen = pick((name) => name.endsWith('.AppImage'))
  }
  if (chosen === null) return null
  const base = updateFeedBaseUrl()
  return base === null ? null : new URL(encodeURIComponent(chosen), base).toString()
}

let started = false
// version the user declined this session — don't nag again until next launch
let dismissedVersion: string | null = null
// re-shows the DTOFFICE_FAKE_UPDATE window so the manual check is
// exercisable in dev runs too
let fakeShowAgain: (() => void) | null = null
let manualCheckInFlight = false
// set by initAutoUpdater; drops the download state of the channel being left
let resetDownloadFlow: (() => void) | null = null
let activeActions: {
  onDownload: () => void
  onInstall: () => void | Promise<void>
  onLater: () => void
  onOpenDownload: () => void
} | null = null

// electron-updater feed name per user-facing channel. The platform suffix is
// appended by electron-updater itself: 'beta' resolves to beta.yml on
// Windows, beta-mac.yml on macOS, beta-linux.yml on Linux x64.
const CHANNEL_FEED: Record<UpdateChannel, string> = { stable: 'latest', beta: 'beta' }

// true once the packaged-run updater is configured; channel switches before
// that (or in dev runs) must not touch electron-updater
let updaterActive = false

// The check in flight is quiet when a background timer started it: the package
// then downloads in the background and the app installs it when it quits
// (genoffice#2389). A check the user asked for — the Help entry, the About
// dialog button, a channel switch — opens the update card instead.
let quietCheck = false

function log(...args: unknown[]): void {
  console.log('[updater]', ...args)
}

const VERIFYING_LABELS: Partial<Record<Lang, string>> = {
  zh: '正在验证更新签名…',
  'zh-TW': '正在驗證更新簽章…',
  en: 'Verifying update signature…',
  vi: 'Đang xác minh chữ ký bản cập nhật…',
  ja: 'アップデートの署名を検証中…',
  ko: '업데이트 서명 확인 중…',
  fr: 'Vérification de la signature…',
  de: 'Updatesignatur wird überprüft…',
  es: 'Verificando la firma de la actualización…',
}

function uiStrings(): UpdateUiStrings {
  const lang = getUiLang()
  return {
    title: tUpd(lang, 'updTitle'),
    headline: tUpd(lang, 'updHeadline'),
    desc: tUpd(lang, 'updDesc'),
    download: tUpd(lang, 'updDownload'),
    later: tUpd(lang, 'updLater'),
    install: tUpd(lang, 'updInstall'),
    downloading: tUpd(lang, 'updDownloading'),
    verifying: VERIFYING_LABELS[lang] ?? VERIFYING_LABELS.en!,
    failed: tUpd(lang, 'updFailed'),
    retry: tUpd(lang, 'updRetry'),
    manualDesc: tUpd(lang, 'updManual'),
    openDownload: tUpd(lang, 'updOpenDownload'),
  }
}

function initialState(version: string): UpdateUiState {
  return {
    phase: 'available',
    version,
    currentVersion: app.getVersion(),
    percent: 0,
    lang: htmlLang(getUiLang()),
    strings: uiStrings(),
  }
}

export function applyUpdateChannel(channel: UpdateChannel): void {
  if (!updaterActive) return
  resetDownloadFlow?.()
  // the user asked for this channel: it gets the card, not a quiet download
  quietCheck = false
  autoUpdater.channel = CHANNEL_FEED[channel]
  // the channel setter unconditionally flips allowDowngrade to true; force it
  // back off since a beta user switching to stable must not downgrade
  autoUpdater.allowDowngrade = false
  log('channel switched:', channel)
  autoUpdater.checkForUpdates().catch((err) => log('check failed:', err?.message ?? err))
}

/** User-triggered check (Help > Check for Updates… / the About dialog button).
 * Unlike the silent launch/periodic checks, every outcome gets explicit
 * feedback: an available update opens the standard update window (even a
 * version dismissed with "later" this session — the user just asked for it),
 * up-to-date and failure each get a dialog, and installs with no self-update
 * mechanism (dev runs, Linux .deb) are pointed at the download page instead
 * of being told they're current. */
export async function checkForUpdatesNow(options?: {
  fromSettings?: boolean
}): Promise<UpdateCheckResult> {
  const fromSettings = options?.fromSettings === true
  const currentVersion = app.getVersion()
  if (manualCheckInFlight) {
    return { outcome: 'busy', currentVersion }
  }
  manualCheckInFlight = true
  try {
    const lang = getUiLang()
    if (fakeShowAgain) {
      fakeShowAgain()
      return { outcome: 'available', currentVersion }
    }
    if (!updaterActive) {
      if (!fromSettings) {
        const { response } = await dialog.showMessageBox({
          type: 'info',
          title: tUpd(lang, 'updTitle'),
          message: tUpd(lang, 'updManual'),
          buttons: ['OK', tUpd(lang, 'updOpenDownload')],
          defaultId: 0,
          cancelId: 0,
        })
        if (response === 1) void shell.openExternal(githubReleasesUrlFromConfig())
      }
      return { outcome: 'unsupported', currentVersion }
    }
    dismissedVersion = null
    // the user asked for it: the card/notification, not a quiet download
    quietCheck = false
    syncUpdateState(
      { ...initialState(currentVersion), phase: 'checking' },
      activeActions ?? undefined,
    )
    let result
    try {
      result = await autoUpdater.checkForUpdatesAndNotify()
      if (result === null) throw new Error('Update check was skipped')
    } catch (err) {
      const message = (err as Error)?.message ?? String(err)
      log('manual check failed:', message)
      syncUpdateState(
        { ...initialState(currentVersion), phase: 'error', error: message },
        activeActions ?? undefined,
      )
      if (!fromSettings) {
        await dialog.showMessageBox({
          type: 'warning',
          title: tUpd(lang, 'updTitle'),
          message: tUpd(lang, 'updCheckFailed'),
          buttons: ['OK'],
          defaultId: 0,
          cancelId: 0,
        })
      }
      return { outcome: 'error', currentVersion, error: message }
    }
    const nextVersion = result.updateInfo?.version
    if (result.isUpdateAvailable) {
      return {
        outcome: 'available',
        version: nextVersion,
        currentVersion,
      }
    }
    syncUpdateState(
      {
        ...initialState(nextVersion ?? currentVersion),
        phase: 'up-to-date',
        percent: 100,
      },
      activeActions ?? undefined,
    )
    if (!fromSettings) {
      await dialog.showMessageBox({
        type: 'info',
        title: tUpd(lang, 'updTitle'),
        message: tUpd(lang, 'updUpToDate', { version: currentVersion }),
        buttons: ['OK'],
        defaultId: 0,
        cancelId: 0,
      })
    }
    return {
      outcome: 'up-to-date',
      version: nextVersion ?? currentVersion,
      currentVersion,
    }
  } finally {
    manualCheckInFlight = false
  }
}

export interface AutoUpdaterTestHooks {
  /** Override embedded `UPDATE_PUBLIC_KEYS` strictly for unit tests. */
  publicKeys?: readonly string[]
  /** Override HTTPS `.sig` fetcher strictly for unit tests. */
  fetchSignature?: (url: string, allowedHosts?: readonly string[]) => Promise<string | null>
  /** Override file deletion strictly for unit tests. */
  removeFile?: (filePath: string) => Promise<void>
}

export function initAutoUpdater(
  getWindow: () => BrowserWindow | null,
  initialChannel: UpdateChannel = 'stable',
  /** Settings › "Check for updates automatically"; read at every background check (genoffice#2127) */
  autoCheckEnabled: () => boolean = () => true,
  /** Settings › "Install updates silently" (off by default): a background check
   *  downloads the package quietly and installs it on quit instead of opening the card */
  silentInstallEnabled: () => boolean = () => false,
  /** Whether the React Home/Shell UI is currently visible (not covered by an editor WebContentsView) */
  isHomeVisible: () => boolean = () => true,
  /** Prompt/confirm unsaved documents before launching the installer & quitting */
  confirmBeforeInstall?: () => Promise<boolean>,
  /** Roll back close-confirmed state if update installation fails without quitting */
  onInstallFailed?: () => void,
  /** Optional hooks used strictly by unit tests (`NODE_ENV === 'test'`). */
  testHooks?: AutoUpdaterTestHooks,
): void {
  const effectiveHooks = process.env.NODE_ENV === 'test' ? testHooks : undefined
  if (started) return
  started = true
  setUpdateParentWindow(getWindow)
  setManualCheckHandler(() => checkForUpdatesNow({ fromSettings: true }))
  setOpenDownloadFallback(() => void shell.openExternal(githubReleasesUrlFromConfig()))

  // dev preview of the update window with a simulated download
  const fakeUpdate = process.env.DTOFFICE_FAKE_UPDATE ?? process.env.GENOFFICE_FAKE_UPDATE
  if (!app.isPackaged && fakeUpdate) {
    initFakeUpdate(getWindow, fakeUpdate)
    return
  }
  // Unpacked runs have no app-update.yml and must not hit GitHub/CDN with a
  // dev version. Windows updates via NSIS (latest.yml), macOS via the zip
  // target + latest-mac.yml (Squirrel.Mac requires a signed, notarized app
  // — dmg is first-install only), Linux via the AppImage target +
  // latest-linux.yml.
  if (!app.isPackaged) return
  const isLinuxAppImage = process.platform === 'linux' && Boolean(process.env.APPIMAGE)
  if (process.platform !== 'win32' && process.platform !== 'darwin' && !isLinuxAppImage) return

  updaterActive = true
  if (process.platform === 'win32') {
    const exePath = typeof app.getPath === 'function' ? app.getPath('exe') : process.execPath
    if (exePath) {
      ;(autoUpdater as unknown as { installDirectory?: string }).installDirectory =
        path.win32.dirname(exePath)
    }
  }
  autoUpdater.channel = CHANNEL_FEED[initialChannel]
  // the channel setter unconditionally flips allowDowngrade to true; force it
  // back off since a beta user switching to stable must not downgrade
  autoUpdater.allowDowngrade = false
  // autoDownload=true enables checkForUpdatesAndNotify() to automatically download
  // new releases while streaming progress & completion events to React via IPC.
  autoUpdater.autoDownload = true
  // On Windows and Linux AppImage, keep autoInstallOnAppQuit off until detached
  // Ed25519 verification finishes cleanly (and re-verify right before every quitAndInstall).
  autoUpdater.autoInstallOnAppQuit = process.platform === 'darwin'
  // full-package policy: never attempt blockmap differential downloads
  autoUpdater.disableDifferentialDownload = true

  const feedHost = (() => {
    const base = updateFeedBaseUrl()
    if (!base) return []
    try {
      return [new URL(base).hostname.toLowerCase()]
    } catch {
      return []
    }
  })()

  installResumeDownload(
    autoUpdater as unknown as Parameters<typeof installResumeDownload>[0],
    undefined,
    undefined,
    { allowedHosts: feedHost, maxArchiveBytes: MAX_UPDATE_ARCHIVE_BYTES },
  )

  // Enforce HTTPS + approved GitHub Releases / baked feed host on every download request.
  const dlExecutor = (
    autoUpdater as unknown as {
      httpExecutor?: {
        download?: (url: URL, dest: string, opts: unknown) => Promise<string>
      }
    }
  ).httpExecutor
  if (dlExecutor && typeof dlExecutor.download === 'function') {
    const origDownload = dlExecutor.download.bind(dlExecutor)
    dlExecutor.download = (url, dest, opts) => {
      if (!isAllowedUpdateDownloadUrl(url.toString(), feedHost)) {
        return Promise.reject(
          new Error(
            `Blocked update download from untrusted host or non-HTTPS URL: ${url.hostname}`,
          ),
        )
      }
      return origDownload(url, dest, opts)
    }
  }

  let latestSeenVersion: string | null = null
  // Installer link for latestSeenVersion; null falls back to GitHub Releases.
  let manualDownloadUrl: string | null = null
  let failedAttempts = 0
  let downloadInFlight = false
  let installInFlight = false
  let phase: UpdatePhase = 'available'
  let percent = 0
  let downloadToken: CancellationToken | null = null
  let downloadGen = 0
  let downloadedFilePath: string | null = null
  let downloadedExpectedSha512: string | null = null
  let downloadedArchiveUrl: string | null = null
  let downloadedSigUrl: string | null = null
  let macSquirrelReady = false
  let macSquirrelError: string | null = null

  const resolvedAssetUrlForInfo = (info: UpdateInfo, filePath?: string | null): string | null => {
    const files = Array.isArray(info.files) ? info.files : []
    const fileBase = filePath ? path.basename(filePath) : null
    const normalizedBase = fileBase ? fileBase.replace(/\s+/g, '.') : null
    const targetExt =
      process.platform === 'win32' ? '.exe' : process.platform === 'linux' ? '.appimage' : '.zip'
    const assetFile =
      (fileBase
        ? files.find((f) => {
            try {
              const p = new URL(f.url, 'https://metadata.invalid/').pathname
              const seg = decodeURIComponent(p.slice(p.lastIndexOf('/') + 1))
              return seg === fileBase || seg.replace(/\s+/g, '.') === normalizedBase
            } catch {
              return f.url === fileBase || f.url.replace(/\s+/g, '.') === normalizedBase
            }
          })
        : undefined) ??
      files.find((f) => f.url.toLowerCase().endsWith(targetExt)) ??
      files.find((f) => {
        const lower = f.url.toLowerCase()
        return lower.endsWith('.zip') || lower.endsWith('.exe') || lower.endsWith('.appimage')
      }) ??
      files[0]
    const rawEntry = assetFile?.url ?? (info as { path?: string }).path
    if (!rawEntry) return null
    const cfg = readAppUpdateConfig()
    return resolveFeedAssetUrl(
      rawEntry,
      info.version,
      cfg.feedBase,
      cfg.releasesBaseUrl,
      cfg.vPrefixedTagName,
    )
  }

  // Secondary hook only (NsisUpdater skips it when publisherName == null, and cache hits
  // bypass doDownloadUpdate); primary Ed25519 enforcement runs in update-downloaded & performInstall.
  if (process.platform === 'win32' && 'verifyUpdateCodeSignature' in autoUpdater) {
    const nsisUpdater = autoUpdater as unknown as {
      verifyUpdateCodeSignature?: (
        publisherNames: string[],
        unescapedTempUpdateFile: string,
      ) => Promise<string | null>
    }
    const prevVerify =
      typeof nsisUpdater.verifyUpdateCodeSignature === 'function'
        ? nsisUpdater.verifyUpdateCodeSignature.bind(nsisUpdater)
        : null
    nsisUpdater.verifyUpdateCodeSignature = async (publisherNames, filePath) => {
      if (prevVerify && Array.isArray(publisherNames) && publisherNames.length > 0) {
        const authErr = await prevVerify(publisherNames, filePath)
        if (authErr) return authErr
      }
      const outcome = await verifySignedUpdateArtifact({
        filePath,
        requireSha512: false,
        expectedVersion: latestSeenVersion ?? '',
        currentVersion: app.getVersion(),
        platform: process.platform,
        downloadUrl: downloadedArchiveUrl,
        allowedDownloadHosts: feedHost,
        publicKeys: effectiveHooks?.publicKeys ?? UPDATE_PUBLIC_KEYS,
        fetchSignature: effectiveHooks?.fetchSignature,
      })
      return outcome.ok ? null : (outcome.error ?? 'Windows installer failed Ed25519 verification.')
    }
  }

  const nativeMacUpdater = (
    autoUpdater as unknown as {
      nativeUpdater?: { on?: (event: string, listener: (...args: unknown[]) => void) => void }
    }
  ).nativeUpdater
  if (process.platform === 'darwin' && typeof nativeMacUpdater?.on === 'function') {
    nativeMacUpdater.on('update-downloaded', () => {
      macSquirrelReady = true
      macSquirrelError = null
    })
    nativeMacUpdater.on('error', (err: unknown) => {
      macSquirrelError = err instanceof Error ? err.message : String(err)
    })
  }

  const isMacSquirrelReady = (): boolean =>
    macSquirrelReady ||
    (autoUpdater as unknown as { squirrelDownloadedUpdate?: boolean }).squirrelDownloadedUpdate ===
      true

  const setPhase = (patch: Partial<UpdateUiState> & { phase: UpdatePhase }): void => {
    phase = patch.phase
    if (patch.percent !== undefined) percent = patch.percent
    pushUpdateState(patch)
  }

  const failToErrorOrManual = (errorMessage?: string): void => {
    failedAttempts += 1
    setPhase({
      phase: failedAttempts >= MANUAL_FALLBACK_AFTER ? 'manual' : 'error',
      ...(errorMessage ? { error: errorMessage } : {}),
    })
  }

  const failDownload = (errorMessage?: string): void => {
    if (!downloadInFlight) return
    downloadInFlight = false
    failToErrorOrManual(errorMessage)
  }

  const clearDownloadedArtifact = (): void => {
    downloadedFilePath = null
    downloadedExpectedSha512 = null
    downloadedArchiveUrl = null
    downloadedSigUrl = null
    macSquirrelReady = false
    macSquirrelError = null
  }

  const removeCachedWindowsUpdateFiles = async (filePath: string | null): Promise<void> => {
    autoUpdater.autoInstallOnAppQuit = false
    const unlinkFile = effectiveHooks?.removeFile ?? ((p: string) => rm(p, { force: true }))
    if (filePath) {
      const targets = [
        filePath,
        `${filePath}.sig`,
        path.join(path.dirname(filePath), 'update-info.json'),
      ]
      for (const target of targets) {
        try {
          await unlinkFile(target)
        } catch {
          // ignore deletion failure for absent cache entries
        }
      }
    }
    try {
      await (
        autoUpdater as unknown as {
          downloadedUpdateHelper?: { clear?: () => Promise<void> }
        }
      ).downloadedUpdateHelper?.clear?.()
    } catch {
      // ignore helper cleanup failure
    }
    clearDownloadedArtifact()
  }

  const verifySignedPlatformUpdate = async (
    stage: 'download' | 'pre-install',
  ): Promise<{ ok: boolean; error?: string }> => {
    const versionToVerify = latestSeenVersion ?? ''
    const outcome = await verifySignedUpdateArtifact({
      filePath: downloadedFilePath,
      expectedSha512: downloadedExpectedSha512,
      requireSha512: false,
      expectedVersion: versionToVerify,
      currentVersion: app.getVersion(),
      platform: process.platform,
      downloadUrl: downloadedArchiveUrl,
      sigUrl: downloadedSigUrl,
      allowedDownloadHosts: feedHost,
      publicKeys: effectiveHooks?.publicKeys ?? UPDATE_PUBLIC_KEYS,
      fetchSignature: effectiveHooks?.fetchSignature,
    })
    if (!outcome.ok) {
      const msg =
        outcome.error ??
        `Downloaded ${process.platform} update failed Ed25519 signature verification.`
      log(`${process.platform} verification rejected (${stage}):`, msg)
      await removeCachedWindowsUpdateFiles(downloadedFilePath)
      return { ok: false, error: msg }
    }
    if (stage === 'download' && outcome.resolvedSignature && downloadedFilePath) {
      try {
        await writeFile(`${downloadedFilePath}.sig`, outcome.resolvedSignature, 'utf8')
      } catch {
        // Ignore if sidecar cache cannot be persisted; pre-install still re-verifies.
      }
    }
    return { ok: true }
  }

  resetDownloadFlow = () => {
    if (latestSeenVersion === null) return
    log('channel switch: dropping', latestSeenVersion, 'in phase', phase)
    autoUpdater.autoInstallOnAppQuit = false
    downloadToken?.cancel()
    downloadToken = null
    downloadGen += 1
    latestSeenVersion = null
    manualDownloadUrl = null
    failedAttempts = 0
    downloadInFlight = false
    installInFlight = false
    phase = 'available'
    percent = 0
    clearDownloadedArtifact()
    clearUpdateState()
  }

  /** Download the version on offer (used for retries or manual trigger). */
  const startDownload = (): void => {
    if (downloadInFlight || phase === 'verifying' || phase === 'downloaded') return
    if (latestSeenVersion === null) {
      void checkForUpdatesNow({ fromSettings: true })
      return
    }
    clearDownloadedArtifact()
    downloadInFlight = true
    setPhase({ phase: 'downloading', percent: 0 })
    const gen = ++downloadGen
    downloadToken = new CancellationToken()
    autoUpdater.downloadUpdate(downloadToken).catch((err) => {
      if (gen !== downloadGen) return
      const message = err?.message ?? String(err)
      log('download failed:', message)
      failDownload(message)
    })
  }

  const performInstall = async (): Promise<void> => {
    const versionToInstall = latestSeenVersion
    if (!versionToInstall) {
      installInFlight = false
      return
    }
    if (process.platform === 'darwin' && !isMacSquirrelReady()) {
      if (downloadedFilePath) {
        const outcome = await prepareAndInstallMacZipUpdate({
          platform: process.platform,
          packaged: app.isPackaged,
          pid: process.pid,
          exePath: typeof app.getPath === 'function' ? app.getPath('exe') : process.execPath,
          resourcesPath: process.resourcesPath,
          env: process.env,
          zipPath: downloadedFilePath,
          expectedSha512: downloadedExpectedSha512,
          expectedVersion: versionToInstall,
          currentVersion: app.getVersion(),
          downloadUrl: downloadedArchiveUrl,
          sigUrl: downloadedSigUrl,
          allowedDownloadHosts: feedHost,
        })
        if (outcome.ok) {
          autoUpdater.autoInstallOnAppQuit = false
          app.quit()
          return
        }
        installInFlight = false
        autoUpdater.autoInstallOnAppQuit = false
        onInstallFailed?.()
        failedAttempts += 1
        setPhase({
          phase:
            outcome.reason === 'not-writable' || failedAttempts >= MANUAL_FALLBACK_AFTER
              ? 'manual'
              : 'error',
          ...(outcome.error ? { error: outcome.error } : {}),
        })
        return
      }
      if (macSquirrelError) {
        installInFlight = false
        autoUpdater.autoInstallOnAppQuit = false
        onInstallFailed?.()
        failToErrorOrManual(macSquirrelError)
        return
      }
    }

    if (process.platform === 'win32' || process.platform === 'linux') {
      const verified = await verifySignedPlatformUpdate('pre-install')
      if (!verified.ok) {
        installInFlight = false
        autoUpdater.autoInstallOnAppQuit = false
        onInstallFailed?.()
        failToErrorOrManual(verified.error)
        return
      }
    }

    setImmediate(() => {
      try {
        autoUpdater.quitAndInstall(true, true)
      } catch (err) {
        installInFlight = false
        autoUpdater.autoInstallOnAppQuit = false
        onInstallFailed?.()
        failToErrorOrManual(err instanceof Error ? err.message : String(err))
      }
    })
  }

  const actions = {
    onDownload: startDownload,
    onInstall: (): void | Promise<void> => {
      if (installInFlight || phase !== 'downloaded') return
      if (latestSeenVersion === null) {
        closeUpdateWindow()
        return
      }
      installInFlight = true
      if (!confirmBeforeInstall) {
        closeUpdateWindow()
        return performInstall()
      }
      return (async () => {
        let confirmed: boolean
        try {
          confirmed = await confirmBeforeInstall()
        } catch (err) {
          log('pre-install close check failed:', err instanceof Error ? err.message : String(err))
          installInFlight = false
          return
        }
        if (!confirmed) {
          installInFlight = false
          return
        }
        closeUpdateWindow()
        await performInstall()
      })()
    },
    onLater: () => {
      dismissedVersion = latestSeenVersion
      closeUpdateWindow()
    },
    onOpenDownload: () => {
      void shell.openExternal(manualDownloadUrl ?? githubReleasesUrlFromConfig())
    },
  }
  activeActions = actions

  autoUpdater.on('checking-for-update', () => {
    if (downloadInFlight || phase === 'verifying' || phase === 'downloaded') return
    if (manualCheckInFlight) {
      syncUpdateState({ ...initialState(app.getVersion()), phase: 'checking' }, actions)
    }
  })

  autoUpdater.on('error', (err) => {
    const message = err?.message ?? String(err)
    log('error:', message)
    if (downloadInFlight) {
      failDownload(message)
      return
    }
    if (phase === 'downloaded') {
      if (
        process.platform === 'darwin' &&
        isSquirrelSignatureError(message) &&
        downloadedFilePath &&
        downloadedExpectedSha512
      ) {
        macSquirrelError = message
        log('Squirrel.Mac signature check failed; keeping verified ZIP for fallback:', message)
        return
      }
      installInFlight = false
      autoUpdater.autoInstallOnAppQuit = false
      failToErrorOrManual(message)
      return
    }
    if (manualCheckInFlight) {
      syncUpdateState(
        { ...initialState(app.getVersion()), phase: 'error', error: message },
        actions,
      )
    }
  })

  autoUpdater.on('update-available', (info: UpdateInfo) => {
    if (!isStrictlyNewerVersion(info.version, app.getVersion())) {
      log('update rejected (anti-downgrade):', info.version, '<=', app.getVersion())
      return
    }
    const sameVersionRecheck = info.version === latestSeenVersion
    if (
      !sameVersionRecheck &&
      (downloadInFlight || phase === 'verifying' || phase === 'downloaded')
    ) {
      log('update available:', info.version, 'ignored while', latestSeenVersion, 'is', phase)
      if (manualCheckInFlight && !isUpdateWindowOpen() && !isHomeVisible()) {
        const version = latestSeenVersion ?? info.version
        showUpdateWindow(getWindow(), { ...initialState(version), phase, percent }, actions)
      }
      return
    }
    if (!sameVersionRecheck) {
      failedAttempts = 0
      phase = 'available'
      percent = 0
      clearDownloadedArtifact()
    }
    latestSeenVersion = info.version
    manualDownloadUrl = manualDownloadUrlFor(info)
    if (autoUpdater.autoDownload && phase !== 'verifying' && phase !== 'downloaded') {
      // electron-updater starts downloading automatically right after update-available
      downloadInFlight = true
    }
    log('update available:', info.version)

    const nextState: UpdateUiState = { ...initialState(info.version), phase, percent }
    syncUpdateState(nextState, actions)

    if (info.version === dismissedVersion && !manualCheckInFlight) return
    if (quietCheck && silentInstallEnabled()) return
    if (sameVersionRecheck && isUpdateWindowOpen()) return
    // Show the separate floating window when an editor WebContentsView hides Home
    if (!isHomeVisible()) {
      showUpdateWindow(getWindow(), nextState, actions)
    }
  })

  autoUpdater.on('update-not-available', (info?: UpdateInfo) => {
    if (downloadInFlight || phase === 'verifying' || phase === 'downloaded') return
    if (manualCheckInFlight) {
      syncUpdateState(
        {
          ...initialState(info?.version ?? app.getVersion()),
          phase: 'up-to-date',
          percent: 100,
        },
        actions,
      )
    }
  })

  autoUpdater.on('download-progress', (progress) => {
    if (latestSeenVersion === null || phase === 'verifying' || phase === 'downloaded') return
    downloadInFlight = true
    setPhase({
      phase: 'downloading',
      percent: progress.percent,
      bytesPerSecond: progress.bytesPerSecond,
      transferred: progress.transferred,
      total: progress.total,
    })
  })

  autoUpdater.on('update-downloaded', (info: UpdateInfo) => {
    if (info.version !== latestSeenVersion) {
      log('downloaded:', info.version, 'ignored (stale after channel switch)')
      return
    }
    log('downloaded:', info.version)
    if (!isStrictlyNewerVersion(info.version, app.getVersion())) {
      log('downloaded update rejected (anti-downgrade):', info.version, '<=', app.getVersion())
      if (process.platform === 'win32' || process.platform === 'linux') {
        autoUpdater.autoInstallOnAppQuit = false
      }
      clearDownloadedArtifact()
      downloadInFlight = false
      failToErrorOrManual('Downloaded update version is not newer than installed version.')
      return
    }
    const resolved = resolveDownloadedUpdateFile(info, autoUpdater)
    if (resolved.expectedSize !== null && resolved.expectedSize > MAX_UPDATE_ARCHIVE_BYTES) {
      log('downloaded update rejected (oversized):', resolved.expectedSize)
      if (process.platform === 'win32' || process.platform === 'linux') {
        autoUpdater.autoInstallOnAppQuit = false
      }
      clearDownloadedArtifact()
      downloadInFlight = false
      failToErrorOrManual('Downloaded update exceeds the maximum allowed size.')
      return
    }
    const resolvedUrl = resolved.downloadUrl ?? resolvedAssetUrlForInfo(info, resolved.filePath)
    if (resolvedUrl && !isAllowedUpdateDownloadUrl(resolvedUrl, feedHost)) {
      log('downloaded update rejected (untrusted host):', resolvedUrl)
      if (process.platform === 'win32' || process.platform === 'linux') {
        autoUpdater.autoInstallOnAppQuit = false
      }
      clearDownloadedArtifact()
      downloadInFlight = false
      failToErrorOrManual('Downloaded update URL is not from an approved HTTPS release host.')
      return
    }
    downloadedFilePath = resolved.filePath
    downloadedExpectedSha512 = resolved.expectedSha512
    downloadedArchiveUrl = resolvedUrl
    downloadedSigUrl = resolved.sigUrl ?? null
    macSquirrelError = null

    if (process.platform === 'win32' || process.platform === 'linux') {
      // BaseUpdater calls addQuitHandler() synchronously right after emitting
      // 'update-downloaded'. Keep autoInstallOnAppQuit off permanently on Windows and Linux
      // so shutdown never invokes BaseUpdater's sync install() bypassing pre-install
      // Ed25519 verification; users trigger verified install via Restart & Install.
      autoUpdater.autoInstallOnAppQuit = false
      setPhase({ phase: 'verifying', percent: 100 })
      const gen = downloadGen
      return (async () => {
        const verified = await verifySignedPlatformUpdate('download')
        if (gen !== downloadGen || info.version !== latestSeenVersion) return
        downloadInFlight = false
        autoUpdater.autoInstallOnAppQuit = false
        if (!verified.ok) {
          failToErrorOrManual(verified.error)
          return
        }
        failedAttempts = 0
        setPhase({ phase: 'downloaded', percent: 100 })
        if (!(quietCheck && silentInstallEnabled()) && !isHomeVisible()) {
          showUpdateWindow(
            getWindow(),
            { ...initialState(info.version), phase: 'downloaded', percent: 100 },
            actions,
          )
        }
      })()
    }

    autoUpdater.autoInstallOnAppQuit = true
    downloadInFlight = false
    failedAttempts = 0
    setPhase({ phase: 'downloaded', percent: 100 })
    if (!(quietCheck && silentInstallEnabled()) && !isHomeVisible()) {
      showUpdateWindow(
        getWindow(),
        { ...initialState(info.version), phase: 'downloaded', percent: 100 },
        actions,
      )
    }
    return
  })

  const check = (): void => {
    // turned off: only an explicit check (Settings, Help › Check for Updates…, a channel switch) asks the feed
    if (!autoCheckEnabled()) return
    quietCheck = true
    autoUpdater.checkForUpdatesAndNotify().catch((err) => log('check failed:', err?.message ?? err))
  }
  // Check immediately when the app starts, then re-check periodically
  check()
  const recheckTimer = setInterval(check, RECHECK_INTERVAL_MS)
  recheckTimer.unref?.()
}

/** unpacked-run simulation: real window + IPC, fake download that completes */
function initFakeUpdate(getWindow: () => BrowserWindow | null, version: string): void {
  let timer: NodeJS.Timeout | null = null
  const actions = {
    onDownload: () => {
      let pct = 0
      pushUpdateState({ phase: 'downloading', percent: 0 })
      timer = setInterval(() => {
        pct += 4
        if (pct >= 100) {
          if (timer) clearInterval(timer)
          pushUpdateState({ phase: 'downloaded', percent: 100 })
        } else {
          pushUpdateState({ phase: 'downloading', percent: pct })
        }
      }, 100)
    },
    onInstall: () => {
      log('[fake] install requested')
      closeUpdateWindow()
    },
    onLater: () => {
      if (timer) clearInterval(timer)
      closeUpdateWindow()
    },
    onOpenDownload: () => {
      log('[fake] open download page requested')
    },
  }
  fakeShowAgain = () => showUpdateWindow(getWindow(), initialState(version), actions)
  setTimeout(() => fakeShowAgain?.(), 1500)
}
