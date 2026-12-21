console.log("Script.js 로드됨.");

// =================================================================================
// [설정] 구글 앱스 스크립트(GAS) 웹 앱 URL을 여기에 입력하세요.
// 'backend_gas_v2.js'를 웹 앱으로 배포한 후 주소를 복사해 넣으세요.
// =================================================================================
const GAS_API_URL = 'https://script.google.com/macros/s/AKfycbzuWS4Q5kTzDRH4IBpeXBa69KngElRdArtTCzTV0NDQsB3y4oABBIzrTLuPOZH5KOPP/exec';
const SUBMIT_MEASUREMENTS_URL = 'https://asia-northeast3-btcwebapp-551bd.cloudfunctions.net/submitMeasurements';
const GET_SUBMISSION_URL = 'https://asia-northeast3-btcwebapp-551bd.cloudfunctions.net/getMeasurementSubmission';
const GET_XLSX_DOWNLOAD_URL = 'https://asia-northeast3-btcwebapp-551bd.cloudfunctions.net/getXlsxDownload';
const SUBMISSION_POLL_INTERVAL_MS = 1000;
const SUBMISSION_POLL_TIMEOUT_MS = 90000;
const FUNCTION_REQUEST_TIMEOUT_MS = 20000;
const XLSX_POLL_INTERVAL_MS = 1500;
const XLSX_POLL_TIMEOUT_MS = 90000;

// --- Firebase Config ---
const firebaseConfig = {
    apiKey: "AIzaSyD4eSO-idxDepO8knAqLLzxX5ZfNCy9NAM",
    authDomain: "btcwebapp-551bd.firebaseapp.com",
    projectId: "btcwebapp-551bd",
    storageBucket: "btcwebapp-551bd.firebasestorage.app",
    messagingSenderId: "237989935469",
    appId: "1:237989935469:web:07fc002a5c2ab2f5858264",
    measurementId: "G-SFSSEHRPMN"
};

// VAPID Key (Public)
const VAPID_KEY = "BCIeuJhwW92Usr-QS3BFOUWnP2pZ4rqulcmZBlxXdv8Ayms7zllnqLy-jNj9NtmOrkJfE9ywMkkj0IegbKxDDmE";

// Initialize Firebase (Compat)
let messaging = null;
try {
    if (!firebase.apps.length) firebase.initializeApp(firebaseConfig);
    messaging = firebase.messaging();
    console.log("Firebase initialized.");
} catch (e) {
    console.error("Firebase initialization failed:", e);
}

// 전역 변수
let currentSheetInfo = null;
let favorites = {};
let isMeasurementDirty = false;
let preparedDownload = null;
let pendingSubmission = null;
let validationData = {};
let sortableInstance = null;
let isSortMode = false;
let resumeSortModeAfterRender = false; // 정렬 화면의 '기본값'으로 폼을 다시 그릴 때 정렬 화면 유지
let isMapViewActive = false;
let selectedFormRequestId = 0;
let xlsxPreparationId = 0;
const APP_DOCUMENT_VERSION = 'production-adoption-4';

// 양식 선택 전 홈 화면에서만 보이는 요소를 한 곳에서 관리합니다.
// 테스트 앱에도 같은 목록과 전환 함수를 두어 화면 상태가 서로 어긋나지 않게 합니다.
const HOME_ONLY_ELEMENT_IDS = [
    'favoritesSection',
    'formMessage',
    'openMapBtn'
];

const LEGACY_NOTIFICATION_SELECTORS = [
    '#notificationToggle',
    '#notificationToggleMain',
    '#mainToggleContainer',
    '#keywordModalOverlay',
    '#keywordModal'
];

function removeLegacyNotificationElements() {
    document.querySelectorAll(LEGACY_NOTIFICATION_SELECTORS.join(',')).forEach((element) => element.remove());
}

function markCurrentDocumentVersion() {
    const url = new URL(window.location.href);
    if (url.searchParams.get('app') === APP_DOCUMENT_VERSION) return;
    url.searchParams.set('app', APP_DOCUMENT_VERSION);
    window.history.replaceState(window.history.state, '', url);
}

function preventBrowserPinchZoom(event) {
    if (event.touches && event.touches.length < 2) return;
    event.preventDefault();
}

for (const eventName of ['gesturestart', 'gesturechange', 'gestureend', 'touchmove']) {
    document.addEventListener(eventName, preventBrowserPinchZoom, { passive: false });
}

removeLegacyNotificationElements();
markCurrentDocumentVersion();
window.addEventListener('pageshow', () => {
    removeLegacyNotificationElements();
    markCurrentDocumentVersion();
    closeMenu();
});

function setHomeOnlyElementsVisible(isVisible) {
    HOME_ONLY_ELEMENT_IDS.forEach((id) => {
        document.getElementById(id)?.classList.toggle('home-only-hidden', !isVisible);
    });
}

// --- API 통신 헬퍼 함수 ---
async function callApi(action, method = 'GET', data = null) {
    let url = GAS_API_URL;
    const options = {
        method: method,
    };

    if (method === 'GET') {
        url += `?action=${action}`;
        if (data) {
            for (const key in data) {
                url += `&${key}=${encodeURIComponent(data[key])}`;
            }
        }
    } else if (method === 'POST') {
        options.body = JSON.stringify({ action, ...data });
        // Google Apps Script 웹 앱은 보통 text/plain으로 보내도 잘 처리하지만, 
        // fetch 특성상 리다이렉트를 따르도록 설정이 필요할 수 있음.
        options.headers = { 'Content-Type': 'text/plain;charset=utf-8' };
    }

    try {
        const response = await fetch(url, options);
        if (!response.ok) {
            throw new Error(`서버 통신 오류: ${response.status}`);
        }
        const result = await response.json();
        return result;
    }
    catch (error) {
        console.error(`API Error (${action}):`, error);
        throw error;
    }
}

// --- Client-side Storage Helper Functions ---
function saveToStorage(key, value) {
    try {
        localStorage.setItem(key, JSON.stringify(value));
    } catch (e) {
        console.error("Error saving to localStorage", e);
        showStatus('즐겨찾기를 저장하는 데 실패했습니다.', 'error', 3000);
    }
}

function getFromStorage(key) {
    try {
        const item = localStorage.getItem(key);
        return item ? JSON.parse(item) : null;
    } catch (e) {
        console.error("Error reading from localStorage", e);
        return null;
    }
}

// --- Sidenav / Hamburger Menu Logic ---
const hamburger = document.getElementById('hamburger');
const sidenav = document.getElementById('sidenav');
const overlay = document.getElementById('overlay');

function closeMenu() {
    sidenav.classList.remove('open');
    overlay.classList.remove('visible');
}

function openMenu() {
    sidenav.classList.add('open');
    overlay.classList.add('visible');
}

if (hamburger) hamburger.addEventListener('click', openMenu);
if (overlay) overlay.addEventListener('click', closeMenu);

const openMapBtn = document.getElementById('openMapBtn');
if (openMapBtn) openMapBtn.addEventListener('click', openMapView);

async function openMapView() {
    if (isMeasurementDirty && !confirm('변경사항이 저장되지 않았습니다. 지도 화면으로 이동하시겠습니까?')) {
        return;
    }

    if (window.BWAAuth && !(await window.BWAAuth.requireMapAccess())) {
        closeMenu();
        return;
    }

    const homeView = document.getElementById('homeView');
    const mapView = document.getElementById('mapView');
    const headerTitle = document.querySelector('.header-title');

    isMapViewActive = true;
    homeView?.classList.add('view-hidden');
    mapView?.classList.remove('view-hidden');
    document.body.classList.add('map-mode');
    if (headerTitle) headerTitle.textContent = '차량기지 도면 지도';

    closeMenu();
    updateHomeButtonVisibility();
    pushMapStateToHistory();
    window.BWAMap?.initialize({ resetView: true });
}

function closeMapView() {
    const homeView = document.getElementById('homeView');
    const mapView = document.getElementById('mapView');
    const headerTitle = document.querySelector('.header-title');

    window.BWAMap?.deactivate?.();
    isMapViewActive = false;
    mapView?.classList.add('view-hidden');
    homeView?.classList.remove('view-hidden');
    document.body.classList.remove('map-mode');
    if (headerTitle) headerTitle.textContent = 'ERP 점검 웹앱';
    updateHomeButtonVisibility();
}

const resetBtn = document.getElementById('resetFavoritesBtn');
if (resetBtn) {
    resetBtn.addEventListener('click', function () {
        if (confirm('정말로 모든 즐겨찾기를 초기화하시겠습니까? 이 작업은 되돌릴 수 없습니다.')) {
            localStorage.removeItem('favorites');
            favorites = {};
            updateFavoriteButtons();
            showStatus('즐겨찾기가 초기화되었습니다.', 'success', 3000);
            closeMenu();
        }
    });
}

// 웹페이지 로드 시 초기화
window.onload = function () {
    document.getElementById('uploadBtn')?.addEventListener('click', handleUpload);
    document.getElementById('adminMenuBtn')?.addEventListener('click', openAdminMenu);
    document.getElementById('formSelect')?.addEventListener('change', loadSelectedForm);
    loadFormList();
    initializeFavorites();
    applyFormRenames();
    updateHomeButtonVisibility();
    addHomeStateToHistory();

    window.addEventListener('popstate', () => {
        if (isMapViewActive) {
            closeMapView();
            return;
        }
        // 정렬 화면에서는 뒤로가기가 정렬 화면만 닫습니다.
        if (isSortMode) {
            setSortMode(false);
            return;
        }
        // 뒤로가기 시 홈 화면으로 복귀
        const formSelect = document.getElementById('formSelect');
        if (formSelect) formSelect.value = '';
        loadSelectedForm();
    });

    // [Issue 3 Fix] 새로고침/닫기 시 변경사항 경고 (beforeunload 복원)
    window.addEventListener('beforeunload', function (e) {
        if (isMeasurementDirty) {
            e.preventDefault();
            e.returnValue = '입력한 측정값이 저장되지 않았습니다. 정말로 페이지를 이동하시겠습니까?';
            return e.returnValue;
        }
    });

    // 앱 시작 시 운영 scope에 서비스 워커를 등록합니다.
    if ('serviceWorker' in navigator) {
        navigator.serviceWorker.register('./firebase-messaging-sw.js?v=production-notifications-2', { scope: './' })
            .then((registration) => {
                console.log('Service Worker registered with scope:', registration.scope);
                void bootstrapFirebaseNotificationMigration(registration);
            }).catch((err) => {
                console.log('Service Worker registration failed:', err);
            });
    }

    initializeNotificationHeaderState();
};

async function bootstrapFirebaseNotificationMigration(registration) {
    if (!messaging || !window.BWANotificationStore ||
        getFromStorage('isNotificationActive') !== true ||
        typeof Notification === 'undefined' || Notification.permission !== 'granted') return;
    try {
        const [identity, token] = await Promise.all([
            window.BWANotificationStore.getOrCreateIdentity(),
            messaging.getToken({ vapidKey: VAPID_KEY, serviceWorkerRegistration: registration })
        ]);
        if (!token) return;
        const response = await fetch('https://asia-northeast3-btcwebapp-551bd.cloudfunctions.net/registerNotificationDevice', {
            method: 'POST',
            cache: 'no-store',
            headers: { Accept: 'application/json', 'Content-Type': 'application/json' },
            body: JSON.stringify({
                deviceId: identity.deviceId,
                deviceSecret: identity.deviceSecret,
                token,
                userAgent: navigator.userAgent,
                keywords: String(getFromStorage('userKeywords', '') || ''),
                active: true
            })
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok || payload.ok !== true) return;
        if (payload.result?.migratedLegacy) {
            saveToStorage('userKeywords', String(payload.result.keywords || ''));
            saveToStorage('isNotificationActive', payload.result.active === true);
        }
    } catch (_) {
        // Existing legacy delivery remains active and migration retries on the next visit.
    }
}

function initializeNotificationHeaderState() {
    const historyButton = document.getElementById('notificationHistoryBtn');
    if (!historyButton) return;
    const active = getFromStorage('isNotificationActive') === true &&
        typeof Notification !== 'undefined' && Notification.permission === 'granted';
    historyButton.classList.toggle('notification-off', !active);
    historyButton.title = active ? '알림 내역' : '알림 꺼짐 · 설정 및 내역';
}

// --- Firebase Notification Logic ---
async function requestNotificationPermission() {
    if (!messaging) {
        showStatus('Firebase가 초기화되지 않았습니다.', 'error');
        return null;
    }

    try {
        const permission = await Notification.requestPermission();
        if (permission === 'granted') {
            console.log('Notification permission granted.');

            let registration = await navigator.serviceWorker.getRegistration();

            if (!registration) {
                console.log('No active registration found. Registering new one...');
                try {
                    registration = await navigator.serviceWorker.register('./firebase-messaging-sw.js', { scope: './' });
                } catch (regErr) {
                    console.error('Explicit registration failed:', regErr);
                    throw new Error('서비스 워커 등록 실패');
                }
            }

            // 등록 대기
            if (!registration.active && registration.installing) {
                await new Promise(resolve => {
                    const worker = registration.installing;
                    worker.addEventListener('statechange', () => {
                        if (worker.state === 'activated') resolve();
                    });
                });
            }

            const token = await messaging.getToken({
                vapidKey: VAPID_KEY,
                serviceWorkerRegistration: registration
            });

            if (token) {
                console.log('FCM Token:', token);
                return token;
            } else {
                console.log('No registration token available.');
                showStatus('토큰을 가져올 수 없습니다.', 'error');
                return null;
            }
        } else {
            console.log('Unable to get permission to notify.');
            showStatus('알림 권한이 거부되었습니다.', 'error');
            return null;
        }
    } catch (err) {
        console.log('An error occurred while retrieving token. ', err);
        showStatus(`알림 설정 실패: ${err.message}`, 'error');
        return null;
    }
}

async function sendTokenToServer(token, keywords = "", isActive = true) {
    // showStatus('서버에 설정을 저장 중입니다...', 'loading'); // 사용자 요청으로 제거
    try {
        const response = await callApi('registerToken', 'POST', {
            token: token,
            userAgent: navigator.userAgent,
            keywords: keywords,
            isActive: isActive
        });
        if (response.success) {
            // showStatus('알림 설정이 저장되었습니다!', 'success', 3000); // 사용자 요청으로 제거
            // 성공 시 로컬 스토리지도 확실히 갱신
            saveToStorage('isNotificationActive', isActive);
            saveToStorage('userKeywords', keywords);
            console.log("서버 저장 성공:", response);
        } else {
            showStatus(`서버 저장 실패: ${response.message}`, 'error');
            console.error("서버 저장 실패:", response);
        }
    } catch (e) {
        console.error(e);
        showStatus('서버 통신 오류', 'error');
    }
}

async function syncNotificationSettingsWithServer() {
    if (!messaging) return;

    // 초기 로딩 시 토글 잠금 (사이드 이펙트 방지)
    // 주의: window.onload 안에 있는 지역 변수 sideToggle 등에 접근 불가하므로
    // DOM에서 직접 가져와야 함.
    const sideToggle = document.getElementById('notificationToggle');
    const mainToggle = document.getElementById('notificationToggleMain');

    if (sideToggle) sideToggle.disabled = true;
    if (mainToggle) mainToggle.disabled = true;

    try {
        // 권한이 없으면 동기화할 토큰도 없음.
        if (Notification.permission !== 'granted') {
            console.log("No notification permission, skipping sync.");
            if (sideToggle) sideToggle.disabled = false;
            if (mainToggle) mainToggle.disabled = false;
            return;
        }

        const token = await messaging.getToken({ vapidKey: VAPID_KEY });
        if (!token) {
            if (sideToggle) sideToggle.disabled = false;
            if (mainToggle) mainToggle.disabled = false;
            return;
        }

        console.log("Fetching settings from server...");
        const response = await callApi('getUserSettings', 'GET', { token: token });
        if (response.success) {
            console.log("Server settings synced:", response);
            // 로컬 스토리지 및 UI 갱신
            saveToStorage('userKeywords', response.keywords || "");
            saveToStorage('isNotificationActive', response.isActive);

            if (sideToggle) {
                sideToggle.checked = response.isActive;
                sideToggle.style.opacity = '1';
            }
            if (mainToggle) {
                mainToggle.checked = response.isActive;
                mainToggle.style.opacity = '1';
            }
        } else {
            console.warn("Failed to fetch settings:", response);
        }
    } catch (e) {
        console.log("Sync failed (not usually an error if first time):", e);
    } finally {
        if (sideToggle) sideToggle.disabled = false;
        if (mainToggle) mainToggle.disabled = false;
    }
}

// --- Keyword Modal Logic ---
function openKeywordModal() {
    document.getElementById('keywordModalOverlay').classList.add('visible');
    document.getElementById('keywordModal').classList.add('visible');
    // TODO: 기존 키워드 불러오기 (서버 연동 전엔 로컬스토리지 or 빈값)
    const storedKeywords = getFromStorage('userKeywords') || '';
    document.getElementById('keywordInput').value = storedKeywords;
    // 참고: 모달이 열려있는 동안은 토글이 잠겨있음 (handleToggleChange에서 설정)
}

function closeKeywordModal() {
    document.getElementById('keywordModalOverlay').classList.remove('visible');
    document.getElementById('keywordModal').classList.remove('visible');

    // 취소 시 토글이 켜져있었다면 끄기 (저장되지 않았으므로)
    // 단, 이미 로컬 state가 active라면(원래 켜져있던 상태에서 수정하려다 취소) 유지해야 하지만,
    // 현재 로직상 ON -> Modal Open 흐름이므로, 
    // 저장을 안했으면 '취소'로 간주하고 토글을 다시 OFF로 돌리는게 맞음.
    // (만약 '수정' 기능이 있다면 로직이 달라져야 함. 현재는 Toggle ON -> Modal임)

    // 하지만 "이미 켜져있는 상태"에서 모달을 열 수 있는 경로가 마땅히 없음 (토글을 껐다 켜야 함).
    // 따라서 취소 = 토글 OFF 원복이 타당함.

    const sideToggle = document.getElementById('notificationToggle');
    const mainToggle = document.getElementById('notificationToggleMain');

    if (sideToggle) sideToggle.checked = false;
    if (mainToggle) mainToggle.checked = false;
}

async function handleKeywordSave() {
    const keywordInput = document.getElementById('keywordInput');
    const keywords = keywordInput.value.trim();

    // 1. Optimistic UI: 즉시 저장 및 UI 반영
    saveToStorage('userKeywords', keywords);
    saveToStorage('isNotificationActive', true);

    // 토글 UI 켜기 (저장 버튼 누른 시점에 켜짐)
    const sideToggle = document.getElementById('notificationToggle');
    const mainToggle = document.getElementById('notificationToggleMain');
    if (sideToggle) sideToggle.checked = true;
    if (mainToggle) mainToggle.checked = true;

    // 모달 닫기
    document.getElementById('keywordModalOverlay').classList.remove('visible');
    document.getElementById('keywordModal').classList.remove('visible');

    // 메뉴 닫기
    closeMenu();

    // showStatus('알림 설정을 저장하고 있습니다...', 'loading'); // 사용자 요청으로 제거

    // 2. 백그라운드: 권한 요청 및 서버 전송
    try {
        const token = await requestNotificationPermission();

        if (token) {
            // 권한 성공: 서버 전송 (await 하되 UI는 이미 완료됨)
            // sendTokenToServer 내부에서 showStatus('success')를 호출하여 완료를 알림
            await sendTokenToServer(token, keywords, true);
        } else {
            // 권한 실패/거부: 롤백(Rollback) 수행
            throw new Error("Token retrieval failed");
        }
    } catch (e) {
        console.error("알림 설정 실패 (롤백):", e);

        // 롤백: 로컬 상태 및 UI 원복
        saveToStorage('isNotificationActive', false);

        const sideToggle = document.getElementById('notificationToggle');
        const mainToggle = document.getElementById('notificationToggleMain');

        if (sideToggle) sideToggle.checked = false;
        if (mainToggle) mainToggle.checked = false;

        showStatus('권한을 얻지 못해 알림 설정을 취소했습니다.', 'error');
    }
}

async function disableNotification() {
    // 키워드 유지: 빈 값("") 대신 기존에 저장된 키워드를 보냄
    const storedKeywords = getFromStorage('userKeywords') || "";

    // 토큰이 있나?
    if (!messaging) return;

    // 현재 토큰 가져오기 (권한이 이미 있으므로 바로 나올 것임)
    try {
        const token = await messaging.getToken({ vapidKey: VAPID_KEY });
        if (token) {
            // isActive만 false로 보냄
            await sendTokenToServer(token, storedKeywords, false);
        }
    } catch (e) {
        console.error("Disable error", e);
    }
}

// 포그라운드 메시지 수신 (페이지가 열려있을 때)
if (messaging) {
    messaging.onMessage((payload) => {
        console.log('Message received. ', payload);
        // Data-only 메시지 처리
        const data = payload.data;
        const title = data.title;
        const options = {
            body: data.body,
            icon: data.icon
        };
        // 브라우저 기본 알림 띄우기 (페이지가 포커스 되어 있어도 알림을 띄우고 싶다면)
        // 또는 커스텀 토스트 메시지 사용 가능
        showStatus(`[알림] ${title}: ${options.body}`, 'success', 5000);
        // 필요 시 new Notification(title, options) 호출 가능 (사용자 제스처 필요할 수 있음)
    });
}

function showStatus(message, type, duration = 0) {
    const statusDiv = document.getElementById('status');
    if (!message) {
        statusDiv.style.opacity = '0';
        setTimeout(() => { statusDiv.style.display = 'none'; }, 300);
        return;
    }
    if (statusDiv.hideTimer) clearTimeout(statusDiv.hideTimer);
    statusDiv.textContent = message;
    statusDiv.className = type;
    statusDiv.style.display = 'block';
    statusDiv.offsetHeight; // force reflow
    statusDiv.style.opacity = '1';

    if (duration > 0) {
        statusDiv.hideTimer = setTimeout(() => {
            statusDiv.style.opacity = '0';
            setTimeout(() => { statusDiv.style.display = 'none'; }, 300);
        }, duration);
    }
}

function renderFormMessage(message) {
    const container = document.getElementById('dynamicFormContainer');
    if (!container) return;
    container.replaceChildren();
    const title = document.createElement('h3');
    title.textContent = '측정값 입력 폼';
    const paragraph = document.createElement('p');
    paragraph.id = 'formMessage';
    paragraph.textContent = message;
    container.append(title, paragraph);
}

function renderFormError(message, retryHandler) {
    const container = document.getElementById('dynamicFormContainer');
    if (!container) return;
    container.replaceChildren();
    const title = document.createElement('h3');
    title.textContent = '측정값 입력 폼';
    const paragraph = document.createElement('p');
    paragraph.className = 'read-error-message';
    paragraph.setAttribute('role', 'alert');
    paragraph.textContent = message;
    const retryButton = document.createElement('button');
    retryButton.type = 'button';
    retryButton.className = 'read-retry-button';
    retryButton.textContent = '다시 시도';
    retryButton.addEventListener('click', retryHandler);
    container.append(title, paragraph, retryButton);
}

function renderListFailure(error) {
    const formSelect = document.getElementById('formSelect');
    const formListStatus = document.getElementById('formListStatus');
    if (formSelect) formSelect.disabled = true;
    if (!formListStatus) return;
    formListStatus.replaceChildren();
    const message = document.createElement('div');
    message.className = 'read-error-message';
    message.setAttribute('role', 'alert');
    message.textContent = `로드 오류: ${error.message}`;
    const retryButton = document.createElement('button');
    retryButton.type = 'button';
    retryButton.className = 'read-retry-button compact';
    retryButton.textContent = '목록 다시 시도';
    retryButton.addEventListener('click', loadFormList);
    formListStatus.append(message, retryButton);
}

// --- iOS PWA Install Guide Logic ---
// 변경: 로드시 체크가 아니라, 토글 동작 시 호출되어 가이드 표시 여부를 결정
function checkIosPwaStatusAndShowGuide() {
    const isIos = /iPad|iPhone|iPod/.test(navigator.userAgent) && !window.MSStream;
    const isStandalone = window.navigator.standalone === true || window.matchMedia('(display-mode: standalone)').matches;

    // 아이폰이면서 브라우저(사파리 등)인 경우
    if (isIos && !isStandalone) {
        const guide = document.getElementById('iosInstallGuide');
        if (guide) {
            guide.classList.add('visible');
        }
        return true; // 가이드를 띄웠음 (차단 필요)
    }
    return false; // 통과
}


function closeIosSettingsGuide() {
    const guide = document.getElementById('iosInstallGuide');
    if (guide) {
        guide.classList.remove('visible');
    }
}

// --- 파일 업로드 로직 ---
// 업로드는 두 단계입니다: ① 파일을 서버에 임시로 올려 측정 항목을 확인(stageUpload)
// ② 모달에서 양식 이름을 받아 정식 양식으로 등록(finalizeUpload) → 즐겨찾기 추가 여부 → 메인 화면.
// 측정값 입력은 사이드바 목록이나 즐겨찾기로만 들어갑니다.
const FORM_NAME_PATTERN = /[\[\]\*\?\/\\:'_]/;

function handleUpload() {
    const fileInput = document.getElementById('excelFile');
    const file = fileInput.files[0];

    if (!file) {
        showStatus('파일을 선택해주세요.', 'error', 3000);
        return;
    }

    closeMenu();
    showStatus('파일을 읽는 중입니다...', 'loading');

    const reader = new FileReader();
    reader.onload = function (e) {
        const base64Data = e.target.result.split(',')[1];
        stageUploadedFile({
            name: file.name,
            mimeType: file.type || 'application/octet-stream',
            data: base64Data
        });
    };
    reader.onerror = function (error) {
        showStatus(`파일 읽기 오류: ${error.message}`, 'error');
    };
    reader.readAsDataURL(file);
}

async function stageUploadedFile(fileData) {
    showStatus('파일을 올리고 측정 항목을 확인하는 중입니다...', 'loading');
    try {
        const response = await callApi('stageUpload', 'POST', { fileData });
        document.getElementById('excelFile').value = '';
        if (!response.success) {
            showStatus(response.message || '업로드에 실패했습니다.', 'error');
            return;
        }
        showStatus('업로드 완료', 'success', 1500);
        openFormNameModal(response);
    } catch (error) {
        showStatus(`서버 통신 오류: ${error.message}`, 'error');
    }
}

// 공용 모달: 즐겨찾기 모달과 같은 모양. 닫을 때 overlay/본문을 함께 지웁니다.
function openAppModal(html, { onBackdrop = null } = {}) {
    const overlay = document.createElement('div');
    overlay.className = 'fav-modal-overlay';
    const modal = document.createElement('div');
    modal.className = 'fav-modal-content app-modal';
    modal.setAttribute('role', 'dialog');
    modal.setAttribute('aria-modal', 'true');
    modal.innerHTML = html;
    document.body.append(overlay, modal);
    const close = () => { overlay.remove(); modal.remove(); };
    if (onBackdrop) overlay.addEventListener('click', () => onBackdrop(close));
    return { modal, close };
}

function escapeHtml(text) {
    return String(text ?? '').replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
}

function formNameProblem(name) {
    if (!name) return '양식 이름을 입력해주세요.';
    if (name.length > 30) return '양식 이름은 30자 이하로 입력해주세요.';
    if (FORM_NAME_PATTERN.test(name)) return "양식 이름에는 [ ] * ? / \\ : ' _ 를 쓸 수 없습니다.";
    return '';
}

// 업로드 성공 → 양식 이름 입력
function openFormNameModal(staged) {
    const { modal, close } = openAppModal(`
        <h4>✅ 업로드에 성공했습니다</h4>
        <p class="app-modal-text">측정 항목 <strong>${Number(staged.rowCount) || 0}개</strong>를 찾았습니다.<br>이 양식의 이름을 정해주세요.</p>
        <input type="text" id="formNameInput" class="app-modal-input" maxlength="30"
            placeholder="예) 호포154, 율리24" autocomplete="off">
        <p class="app-modal-hint">ERP 작업보고 장소 이름과 같게 지어야 통합자동화와 연결됩니다.</p>
        <p id="formNameError" class="app-modal-error" role="alert"></p>
        <div class="fav-modal-buttons">
            <button type="button" id="formNameCancel">업로드 취소</button>
            <button type="button" id="formNameSave" class="primary">등록</button>
        </div>
    `);
    const input = modal.querySelector('#formNameInput');
    const error = modal.querySelector('#formNameError');
    const saveBtn = modal.querySelector('#formNameSave');
    const cancelBtn = modal.querySelector('#formNameCancel');
    setTimeout(() => input.focus(), 50);

    const setBusy = (busy, label) => {
        saveBtn.disabled = busy;
        cancelBtn.disabled = busy;
        input.disabled = busy;
        saveBtn.textContent = label || '등록';
    };

    async function submit(userChoice) {
        const name = input.value.trim();
        const problem = formNameProblem(name);
        error.textContent = problem;
        if (problem) { input.focus(); return; }
        setBusy(true, '등록 중...');
        try {
            const response = await callApi('finalizeUpload', 'POST', {
                uploadToken: staged.uploadToken, formName: name, userChoice
            });
            if (response.success) {
                close();
                openFavoriteOfferModal(response.sheetName);
                return;
            }
            setBusy(false);
            if (response.requiresChoice) {
                if (confirm(response.message)) { submit('overwrite'); return; }
                error.textContent = '다른 이름을 입력해주세요.';
                input.select();
                return;
            }
            if (response.expired) { close(); showStatus(response.message, 'error'); return; }
            error.textContent = response.message || '등록에 실패했습니다.';
        } catch (err) {
            setBusy(false);
            error.textContent = `서버 통신 오류: ${err.message}`;
        }
    }

    saveBtn.addEventListener('click', () => submit());
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') submit(); });
    cancelBtn.addEventListener('click', async () => {
        if (!confirm('업로드를 취소할까요? 올린 파일은 등록되지 않습니다.')) return;
        close();
        try { await callApi('cancelUpload', 'POST', { uploadToken: staged.uploadToken }); } catch (e) { }
        showStatus('업로드를 취소했습니다.', 'success', 2500);
    });
}

// 등록 성공 → 즐겨찾기 추가 여부
function openFavoriteOfferModal(sheetName) {
    const { modal, close } = openAppModal(`
        <h4>⭐ 즐겨찾기에 추가할까요?</h4>
        <p class="app-modal-text">'<strong>${escapeHtml(sheetName)}</strong>' 양식을 메인 화면 즐겨찾기에 추가합니다.</p>
        <div class="fav-modal-buttons">
            <button type="button" id="favOfferNo">아니오</button>
            <button type="button" id="favOfferYes" class="primary">예</button>
        </div>
    `);
    modal.querySelector('#favOfferNo').addEventListener('click', () => {
        close();
        finishFormRegistration(sheetName, '');
    });
    modal.querySelector('#favOfferYes').addEventListener('click', () => {
        close();
        const empty = [1, 2, 3].find((slot) => !favorites[slot]);
        if (empty) {
            setFavoriteSlot(empty, sheetName);
            finishFormRegistration(sheetName, `즐겨찾기 ${empty}번에 추가했습니다.`);
        } else {
            openFavoriteSlotModal(sheetName);
        }
    });
}

// 즐겨찾기 3칸이 다 찼으면 바꿀 칸을 고릅니다.
function openFavoriteSlotModal(sheetName) {
    const buttons = [1, 2, 3].map((slot) =>
        `<button type="button" class="app-slot-button" data-slot="${slot}">${slot}. ${escapeHtml(favorites[slot]?.displayName || '')}</button>`
    ).join('');
    const { modal, close } = openAppModal(`
        <h4>즐겨찾기 칸 선택</h4>
        <p class="app-modal-text">즐겨찾기가 가득 찼습니다. '<strong>${escapeHtml(sheetName)}</strong>'(으)로 바꿀 칸을 골라주세요.</p>
        <div class="app-slot-list">${buttons}</div>
        <div class="fav-modal-buttons">
            <button type="button" id="favSlotSkip">추가 안 함</button>
        </div>
    `);
    modal.querySelectorAll('.app-slot-button').forEach((btn) => {
        btn.addEventListener('click', () => {
            const slot = btn.dataset.slot;
            close();
            setFavoriteSlot(slot, sheetName);
            finishFormRegistration(sheetName, `즐겨찾기 ${slot}번을 바꿨습니다.`);
        });
    });
    modal.querySelector('#favSlotSkip').addEventListener('click', () => {
        close();
        finishFormRegistration(sheetName, '');
    });
}

function setFavoriteSlot(slot, sheetName) {
    favorites[slot] = { sheetName, displayName: sheetName };
    saveToStorage('favorites', favorites);
    updateFavoriteButtons();
}

// 마지막 안내 후 메인 화면으로. 새 양식이 목록에 보일 때까지 목록을 몇 번 다시 받습니다(서버 반영에 몇 초 걸림).
function finishFormRegistration(sheetName, extraMessage) {
    const { modal, close } = openAppModal(`
        <h4>🎉 양식등록에 성공했습니다</h4>
        <p class="app-modal-text">'<strong>${escapeHtml(sheetName)}</strong>' 양식을 등록했습니다.${extraMessage ? `<br>${escapeHtml(extraMessage)}` : ''}<br>
        측정값 입력은 메뉴(☰)의 양식 목록이나 즐겨찾기에서 시작하세요.</p>
        <div class="fav-modal-buttons">
            <button type="button" id="registerDone" class="primary">확인</button>
        </div>
    `, { onBackdrop: (closeFn) => { closeFn(); goHome(); } });
    modal.querySelector('#registerDone').addEventListener('click', () => { close(); goHome(); });
    void waitForFormInList(sheetName);
}

function goHome() {
    const formSelect = document.getElementById('formSelect');
    if (formSelect) formSelect.value = '';
    loadSelectedForm();
}

async function waitForFormInList(sheetName, { absentName = null, attempts = 10, intervalMs = 2000 } = {}) {
    for (let i = 0; i < attempts; i++) {
        await loadFormList();
        const options = [...document.getElementById('formSelect').options];
        const hasNew = options.some((o) => o.value === sheetName);
        const oldGone = !absentName || !options.some((o) => o.value === absentName);
        if (hasNew && oldGone) return true;
        await sleep(intervalMs);
    }
    return false;
}

// --- 관리자 메뉴 ---
// 비밀번호는 이 화면을 연 동안만 메모리에 두고, 서버(Apps Script 스크립트 속성 ADMIN_PASSWORD)가 매번 확인합니다.
let adminPassword = '';

function openAdminMenu() {
    closeMenu();
    if (adminPassword) { openAdminPanel(); return; }
    const { modal, close } = openAppModal(`
        <h4>🔧 관리자 메뉴</h4>
        <p class="app-modal-text">관리자 비밀번호를 입력해주세요.</p>
        <input type="password" id="adminPasswordInput" class="app-modal-input" autocomplete="current-password">
        <p id="adminLoginError" class="app-modal-error" role="alert"></p>
        <div class="fav-modal-buttons">
            <button type="button" id="adminLoginCancel">닫기</button>
            <button type="button" id="adminLoginOk" class="primary">확인</button>
        </div>
    `, { onBackdrop: (closeFn) => closeFn() });
    const input = modal.querySelector('#adminPasswordInput');
    const error = modal.querySelector('#adminLoginError');
    const okBtn = modal.querySelector('#adminLoginOk');
    setTimeout(() => input.focus(), 50);
    async function login() {
        if (!input.value) { error.textContent = '비밀번호를 입력해주세요.'; return; }
        okBtn.disabled = true;
        okBtn.textContent = '확인 중...';
        try {
            const response = await callApi('verifyAdmin', 'POST', { password: input.value });
            if (response.success) {
                adminPassword = input.value;
                close();
                openAdminPanel();
                return;
            }
            error.textContent = response.message || '확인에 실패했습니다.';
        } catch (err) {
            error.textContent = `서버 통신 오류: ${err.message}`;
        }
        okBtn.disabled = false;
        okBtn.textContent = '확인';
    }
    okBtn.addEventListener('click', login);
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter') login(); });
    modal.querySelector('#adminLoginCancel').addEventListener('click', close);
}

function openAdminPanel() {
    const formSelect = document.getElementById('formSelect');
    const options = [...formSelect.options].filter((o) => o.value)
        .map((o) => `<option value="${escapeHtml(o.value)}">${escapeHtml(o.value)}</option>`).join('');
    const { modal, close } = openAppModal(`
        <h4>🔧 관리자 메뉴</h4>
        <div class="admin-section">
            <h5>양식 이름 변경</h5>
            <label class="app-modal-label" for="adminRenameFrom">바꿀 양식</label>
            <select id="adminRenameFrom">${options || '<option value="">양식이 없습니다</option>'}</select>
            <label class="app-modal-label" for="adminRenameTo">새 이름</label>
            <input type="text" id="adminRenameTo" class="app-modal-input" maxlength="30"
                placeholder="예) 호포154, 율리24" autocomplete="off">
            <p class="app-modal-hint">이름을 바꾸면 각 기기의 즐겨찾기와 오늘 임시 저장값은 새 이름으로 이어지지 않습니다.</p>
            <p id="adminRenameError" class="app-modal-error" role="alert"></p>
            <div class="fav-modal-buttons">
                <button type="button" id="adminRenameBtn" class="primary">이름 변경</button>
            </div>
        </div>
        <div class="fav-modal-buttons">
            <button type="button" id="adminLogout">관리자 나가기</button>
            <button type="button" id="adminClose">닫기</button>
        </div>
    `, { onBackdrop: (closeFn) => closeFn() });
    const from = modal.querySelector('#adminRenameFrom');
    const to = modal.querySelector('#adminRenameTo');
    const error = modal.querySelector('#adminRenameError');
    const renameBtn = modal.querySelector('#adminRenameBtn');

    renameBtn.addEventListener('click', async () => {
        const oldName = from.value;
        const newName = to.value.trim();
        const problem = !oldName ? '바꿀 양식을 골라주세요.' : formNameProblem(newName);
        error.textContent = problem;
        if (problem) return;
        if (!confirm(`'${oldName}' → '${newName}'\n양식 이름을 바꿀까요?`)) return;
        renameBtn.disabled = true;
        renameBtn.textContent = '변경 중...';
        try {
            const response = await callApi('renameForm', 'POST', { password: adminPassword, oldName, newName });
            if (!response.success) {
                if (/비밀번호/.test(response.message || '')) adminPassword = '';
                error.textContent = response.message || '이름 변경에 실패했습니다.';
                return;
            }
            // 이 기기의 설정은 바로 옮깁니다. 다른 기기는 앱을 열 때 이름 변경 이력을 보고 옮깁니다.
            moveLocalFormSettings(oldName, response.sheetName);
            close();
            showStatus(`'${oldName}' → '${response.sheetName}' 이름을 바꿨습니다. 목록 반영 중...`, 'loading');
            const listed = await waitForFormInList(response.sheetName, { absentName: oldName });
            showStatus(listed ? '양식 이름 변경이 목록에 반영되었습니다.' : '이름은 바뀌었지만 목록 반영이 늦어지고 있습니다. 잠시 후 새로고침해주세요.',
                listed ? 'success' : 'error', 4000);
        } catch (err) {
            error.textContent = `서버 통신 오류: ${err.message}`;
        } finally {
            renameBtn.disabled = false;
            renameBtn.textContent = '이름 변경';
        }
    });
    modal.querySelector('#adminLogout').addEventListener('click', () => { adminPassword = ''; close(); });
    modal.querySelector('#adminClose').addEventListener('click', close);
}

// --- 양식 이름 변경 따라가기 ---
// 서버의 이름 변경 이력(publicCache/formRenames)을 보고, 이 기기에 옛 이름으로 저장된
// 즐겨찾기·항목 순서·소수점 설정을 새 이름으로 옮깁니다. 한 번 옮긴 이력은 다시 적용하지 않습니다
// (나중에 옛 이름으로 새 양식을 올려도 그 설정을 건드리지 않도록).
const APPLIED_RENAMES_KEY = 'appliedFormRenames';

function moveLocalFormSettings(from, to) {
    if (!from || !to || from === to) return;
    let favoritesChanged = false;
    for (const slot of Object.keys(favorites)) {
        if (favorites[slot]?.sheetName === from) {
            favorites[slot] = { sheetName: to, displayName: to };
            favoritesChanged = true;
        }
    }
    if (favoritesChanged) {
        saveToStorage('favorites', favorites);
        updateFavoriteButtons();
    }
    for (const keyFor of [getOrderStorageKey, getDecimalStorageKey]) {
        const oldKey = keyFor(from);
        const value = localStorage.getItem(oldKey);
        if (value === null) continue;
        if (localStorage.getItem(keyFor(to)) === null) localStorage.setItem(keyFor(to), value);
        localStorage.removeItem(oldKey);
    }
}

async function applyFormRenames() {
    let entries;
    try {
        entries = await window.BWAProductionRead.loadFormRenames();
    } catch (error) {
        console.warn('양식 이름 변경 이력을 읽지 못했습니다.', error);
        return;
    }
    const idOf = (entry) => `${entry.from}>${entry.to}@${entry.renamedAt}`;
    const applied = new Set(getFromStorage(APPLIED_RENAMES_KEY) || []);
    for (const entry of entries) {
        if (applied.has(idOf(entry))) continue;
        moveLocalFormSettings(entry.from, entry.to);
        applied.add(idOf(entry));
    }
    // 서버 이력에서 빠진(90일 지난) 항목은 기기에서도 지웁니다.
    const current = new Set(entries.map(idOf));
    saveToStorage(APPLIED_RENAMES_KEY, [...applied].filter((id) => current.has(id)));
}

// --- 동적 폼 생성 ---
function createDynamicForm(formData, formTitle) {
    const formContainer = document.getElementById('dynamicFormContainer');
    const sheetName = currentSheetInfo.sheetName;
    hideDecimalHint();
    closeDecimalPicker();

    // [1] 저장된 순서가 있으면 데이터 정렬
    formData = sortFormData(formData, sheetName);

    // 날짜 포맷
    let lastDateStr = '';
    let fileDateStr = '';
    if (currentSheetInfo?.lastModifiedDate) {
        try {
            const d = new Date(currentSheetInfo.lastModifiedDate);
            lastDateStr = `(${d.getFullYear().toString().slice(2, 4)}.${('0' + (d.getMonth() + 1)).slice(-2)}.${('0' + d.getDate()).slice(-2)})`;
            fileDateStr = `${d.getFullYear().toString().slice(2, 4)}${('0' + (d.getMonth() + 1)).slice(-2)}${('0' + d.getDate()).slice(-2)}`;
        } catch (e) { }
    }

    // 엑셀 다운로드 버튼
    let downloadBtnHtml = '';
    if (formTitle) {
        downloadBtnHtml = `<button id="xlsxDownloadBtn"
        disabled
        style="width: auto; margin-left: 5px; margin-right: 5px; font-size:0.9em; padding: 6px 10px; background-color: #ccc; color: #666;
              border: none; border-radius: 4px; font-weight: bold; cursor: not-allowed;">
        저장 후 XLSX
      </button>`
    }

    // [1] 간격 선택 (정렬 화면에서만 보임). 4px(좁게), 8px(보통), 12px(넓게)
    const spacingSelectHtml = createSpacingDropdownHtml();

    // [2]정렬 초기화 버튼 (평소에는 숨겨져 있음 display: none)
    const resetBtnHtml = `
        <button id="resetOrderBtn" type="button" title="초기 순서로 복원"
            style="display: none; width: auto; padding: 6px 10px; margin-left: 5px; margin-right: 5px; font-size:0.9em; align-items: center; justify-content: center;
                   background:transparent; color: #666; border: 1px solid #ffcdd2; border-radius: 4px;">
            <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
                <polyline points="1 4 1 10 7 10"></polyline>
                <path d="M3.51 15a9 9 0 1 0 2.13-9.36L1 10"></path>
            </svg>
            기본값
        </button>`;

    // 초기화
    setHomeOnlyElementsVisible(false);

    const oldForm = document.getElementById('measurementForm');
    if (oldForm) oldForm.remove();

    // [2] 헤더 구성: 제목 + 순서변경 버튼 + 다운로드 버튼
    let h3 = formContainer.querySelector('h3');
    if (!h3) {
        h3 = document.createElement('h3');
        formContainer.prepend(h3);
    }

    // 순서 변경 버튼 HTML
    const sortBtnHtml = `
        <button id="toggleSortBtn" type="button"
            style="margin-left:auto; width:auto; padding: 6px 10px; background:transparent; color:#333; border:1px solid #ccc; font-size:0.9em;">
            ⇅ 정렬
        </button>`;

    h3.style.display = 'flex';
    h3.style.alignItems = 'center';
    h3.style.justifyContent = 'space-between';
    h3.style.flexWrap = 'nowrap';
    h3.style.marginBottom = '16px';
    h3.style.gap = '5px';

    // 제목 영역
    h3.innerHTML = `
        <span style="flex: 1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; font-size: 1.1em;">
            ${formTitle || '측정값 입력 폼'}
        </span>
        <div style="display: flex; flex-shrink: 0;">
            ${spacingSelectHtml} ${resetBtnHtml} ${downloadBtnHtml} ${sortBtnHtml}
        </div>
    `;

    document.getElementById('xlsxDownloadBtn')?.addEventListener('click', () => {
        triggerPreparedDownload('xlsxDownloadBtn');
    });
    bindSpacingDropdown();
    document.getElementById('resetOrderBtn')?.addEventListener('click', handleResetOrder);
    document.getElementById('toggleSortBtn')?.addEventListener('click', toggleSortMode);

    const formElement = document.createElement('form');
    formElement.id = 'measurementForm';

    if (!formData || !Array.isArray(formData) || formData.length === 0) {
        formContainer.innerHTML += '<p class="error">데이터가 없습니다.</p>';
        return;
    }

    const uniqueIds = formData.map(d => d.uniqueId).filter(id => id);
    if (uniqueIds.length > 0) loadValidationData(uniqueIds);

    // [3] 폼 필드 생성 Loop
    let prevLocPrefix = null;

    const prefillTodayValues = currentSheetInfo?.hasTodayMeasurementCache === true;
    const decimalOverrides = getDecimalOverrides(sheetName);

    // 정렬 화면에서만 보이는 소수점 열 머리글 (.form-group이 아니라 드래그·저장 대상이 아님)
    const decimalHeader = document.createElement('div');
    decimalHeader.className = 'decimal-column-header';
    decimalHeader.innerHTML = '<span class="decimal-column-hint">핸들(☰)로 순서를 바꿀 수 있습니다</span>' +
        '<span class="decimal-column-title">소수점<br>자리수</span>';
    formElement.appendChild(decimalHeader);

    formData.forEach((data, index) => {
        const formGroup = document.createElement('div');
        formGroup.className = 'form-group';
        formGroup.dataset.uniqueId = data.uniqueId; // 정렬 저장을 위해 ID 심어둠

        // 위치(Location) 변경 시 구분선 처리 (별도 div 대신 클래스 추가)
        const currLocPrefix = (data.location || '').substring(0, 3);
        if (index > 0 && prevLocPrefix !== null && prevLocPrefix !== currLocPrefix) {
            formGroup.classList.add('group-start'); // CSS에서 border-top 처리
        }
        prevLocPrefix = currLocPrefix;

        // 드래그 핸들 추가 (햄버거 아이콘)
        const handle = document.createElement('div');
        handle.className = 'drag-handle';
        handle.innerHTML = '☰'; // 또는 SVG 아이콘 사용
        formGroup.appendChild(handle);

        const locationSpan = document.createElement('span');
        locationSpan.className = 'item-location';
        locationSpan.textContent = data.location;

        const itemSpan = document.createElement('span');
        itemSpan.className = 'item-detail';

        let itemText = '';
        let placeholderText = '측정값';
        const words = (data.item || '').trim().split(/\s+/).filter(w => w);
        if (words.length > 1) {
            placeholderText = words.pop();
            itemText = words.join(' ');
        } else if (words.length === 1) {
            itemText = words[0];
            placeholderText = words[0];
        }
        itemSpan.textContent = itemText;

        const input = document.createElement('input');
        input.type = 'number';
        input.inputMode = 'decimal';
        input.step = 'any';
        input.placeholder = placeholderText;
        input.value = prefillTodayValues ? String(data.value ?? '') : '';
        input.dataset.location = data.location;
        input.dataset.item = data.item;
        input.dataset.unit = data.unit;
        input.dataset.uniqueId = data.uniqueId;

        // 소수점 자리수: 양식 기본값 + 이 기기 설정
        const decimalKey = decimalRowKey(data);
        const defaultPlaces = normalizeDecimalPlacesValue(data.decimalPlaces);
        const customPlaces = normalizeDecimalPlacesValue(decimalOverrides[decimalKey]);
        input.dataset.decimalKey = decimalKey;
        if (defaultPlaces !== null) input.dataset.decimalDefault = String(defaultPlaces);
        if (data.decimalSource) input.dataset.decimalSource = data.decimalSource;
        if (customPlaces !== null && customPlaces !== defaultPlaces) {
            input.dataset.decimalCustom = String(customPlaces);
        }

        input.addEventListener('blur', function () {
            handleMeasurementBlur(this);
            validateInputValue(this);
        });

        const unitSpan = document.createElement('span');
        unitSpan.className = 'measurement-unit';
        unitSpan.textContent = data.unit || '';

        formGroup.appendChild(locationSpan);
        formGroup.appendChild(itemSpan);
        formGroup.appendChild(input);
        formGroup.appendChild(unitSpan);
        formGroup.appendChild(createDecimalSetting(input));

        formElement.appendChild(formGroup);
    });

    // 폼 생성 직후, 저장된 간격 설정이 있다면 적용
    const savedSpacing = localStorage.getItem('userFormSpacing');
    if (savedSpacing) handleSpacingChange(savedSpacing);

    const submitButton = document.createElement('button');
    submitButton.type = 'button';
    submitButton.textContent = '측정값 저장';
    submitButton.id = 'saveMeasurements';
    submitButton.onclick = saveMeasurements;
    submitButton.disabled = !currentSheetInfo?.formKey;
    if (submitButton.disabled) submitButton.textContent = '목록 반영 후 저장';

    const submissionStatus = document.createElement('div');
    submissionStatus.id = 'submissionStatus';
    submissionStatus.className = 'submission-status status-idle';
    submissionStatus.setAttribute('role', 'status');
    submissionStatus.textContent = currentSheetInfo?.formKey
        ? '저장 대기'
        : '업로드 양식을 목록에서 다시 선택한 뒤 저장할 수 있습니다.';
    formElement.appendChild(submissionStatus);

    // 저장 버튼은 드래그 영역 밖이어야 안전하므로 formElement 밖이나 마지막에 배치
    formElement.appendChild(submitButton);
    formContainer.appendChild(formElement);

    formElement.addEventListener('input', () => {
        isMeasurementDirty = true;
        pendingSubmission = null;
        updateSubmissionStatus('입력값이 변경되었습니다.', 'idle');
    });
    addHomeStateToHistory();

    // [4] Sortable 초기화 (비활성화 상태로 시작)
    initSortable();

    // 새 폼은 일반 화면으로 시작합니다. 정렬 화면의 '기본값'으로 다시 그린 경우만 정렬 화면을 이어갑니다.
    isSortMode = false;
    if (resumeSortModeAfterRender) {
        resumeSortModeAfterRender = false;
        enterSortMode();
    }
    void prepareXlsxForCurrentRevision();
}

// --- XLSX 다운로드 준비 ---
async function fetchXlsxDownload(formKey, expectedRevision = null) {
    return fetchFunctionJson(GET_XLSX_DOWNLOAD_URL, {
        formKey,
        ...(expectedRevision ? { expectedRevision } : {})
    });
}

function xlsxDateForRevision(revision) {
    const parsed = new Date(revision);
    const date = Number.isNaN(parsed.getTime()) ? new Date() : parsed;
    return `${String(date.getFullYear()).slice(-2)}${String(date.getMonth() + 1).padStart(2, '0')}${String(date.getDate()).padStart(2, '0')}`;
}

function renderPreparedXlsx(download) {
    preparedDownload = download;
    const button = document.getElementById('xlsxDownloadBtn');
    if (!button) return;
    button.disabled = false;
    button.style.backgroundColor = '#4CAF50';
    button.style.color = 'white';
    button.style.cursor = 'pointer';
    button.textContent = `⬇ ${xlsxDateForRevision(download.revision)} 엑셀`;
    delete button.dataset.prepareRetry;
}

// 저장이 끝나면 예전 날짜 파일은 더 이상 최신이 아니므로, 새 파일이 준비될 때까지 버튼을 '준비중'으로 둡니다.
function markXlsxPending() {
    const preparationId = ++xlsxPreparationId;
    preparedDownload = null;
    const button = document.getElementById('xlsxDownloadBtn');
    if (!button) return preparationId;
    button.disabled = true;
    button.style.backgroundColor = '#ccc';
    button.style.color = '#666';
    button.style.cursor = 'not-allowed';
    button.textContent = '준비중..';
    delete button.dataset.prepareRetry;
    return preparationId;
}

async function prepareXlsxForCurrentRevision({ reportStatus = false, expectedRevision = null } = {}) {
    if (!currentSheetInfo) return false;
    const preparationId = ++xlsxPreparationId;
    const sheetInfo = { ...currentSheetInfo };
    const desiredRevision = expectedRevision || sheetInfo.lastModifiedDate || sheetInfo.sourceRevision;
    const button = document.getElementById('xlsxDownloadBtn');
    if (button && !preparedDownload) {
        button.disabled = true;
        button.textContent = '준비중..';
        delete button.dataset.prepareRetry;
    }
    const deadline = Date.now() + XLSX_POLL_TIMEOUT_MS;
    do {
        try {
            const result = await fetchXlsxDownload(sheetInfo.formKey, desiredRevision);
            if (preparationId !== xlsxPreparationId) return false;
            // 저장 직후(expectedRevision 지정)에는 방금 저장한 값이 빠진 예전 파일을 내보이지 않습니다.
            if (result.latest && (result.status === 'ready' || !expectedRevision)) {
                renderPreparedXlsx(result.latest);
            }
            if (result.status === 'ready' && result.latest) {
                if (reportStatus) updateSubmissionStatus('저장 및 XLSX 준비 완료', 'synced');
                return true;
            }
            if (result.status === 'unavailable' || result.status === 'failed') break;
        } catch (error) {
            console.error(error);
            break;
        }
        await sleep(XLSX_POLL_INTERVAL_MS);
    } while (Date.now() < deadline && preparationId === xlsxPreparationId);

    if (preparationId !== xlsxPreparationId) return false;
    showXlsxRetry();
    if (reportStatus) updateSubmissionStatus('저장 완료 · XLSX 준비 지연', 'xlsx-error');
    return false;
}

// 파일이 제때 준비되지 않으면 버튼을 다시 누를 수 있게 둡니다(누르면 준비된 최신 파일을 받습니다).
function showXlsxRetry() {
    const button = document.getElementById('xlsxDownloadBtn');
    if (preparedDownload || !button) return;
    button.disabled = false;
    button.dataset.prepareRetry = 'true';
    button.textContent = 'XLSX 준비 다시 시도';
}

async function triggerPreparedDownload(buttonId) {
    const button = document.getElementById(buttonId);
    if (!currentSheetInfo?.formKey) return;
    const originalText = button?.textContent;
    if (button) button.disabled = true;
    try {
        const result = await fetchXlsxDownload(currentSheetInfo.formKey);
        if (!result.latest) {
            alert('파일이 아직 준비되지 않았습니다.');
            return;
        }
        renderPreparedXlsx(result.latest);
        const a = document.createElement('a');
        a.href = result.latest.downloadUrl;
        a.download = result.latest.filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
    } catch (error) {
        console.error(error);
        alert(`XLSX 다운로드 오류: ${error.message}`);
    } finally {
        if (button) {
            button.disabled = false;
            if (!preparedDownload && originalText) button.textContent = originalText;
        }
    }
}

// --- 측정값 저장 ---
function updateSubmissionStatus(message, status = 'idle') {
    const element = document.getElementById('submissionStatus');
    if (!element) return;
    element.className = `submission-status status-${status}`;
    element.textContent = message;
}

function createIdempotencyKey() {
    if (!window.crypto || typeof window.crypto.randomUUID !== 'function') {
        throw new Error('SECURE_RANDOM_UUID_UNAVAILABLE');
    }
    return window.crypto.randomUUID();
}

function collectMeasurements() {
    const inputs = Array.from(document.querySelectorAll('#measurementForm input[type="number"]'));
    if (!currentSheetInfo || inputs.length !== currentSheetInfo.rowCount) {
        throw new Error('FORM_STATE_MISMATCH');
    }
    return inputs.map((input) => {
        const decimalPlaces = effectiveDecimalPlaces(input);
        const measurement = {
            uniqueId: input.dataset.uniqueId || '',
            location: input.dataset.location || '',
            item: input.dataset.item || '',
            value: formatDecimalText(input.value, decimalPlaces),
            unit: input.dataset.unit || ''
        };
        // 자리수가 정해진 항목만 보냅니다. 서버는 이 값을 양식 J열보다 우선합니다.
        if (decimalPlaces !== null) measurement.decimalPlaces = decimalPlaces;
        return measurement;
    });
}

function submissionPayload() {
    if (!currentSheetInfo?.formKey || !currentSheetInfo?.sourceRevision) {
        throw new Error('FIRESTORE_FORM_STATE_REQUIRED');
    }
    const payload = {
        schemaVersion: 1,
        idempotencyKey: pendingSubmission?.idempotencyKey || createIdempotencyKey(),
        formKey: currentSheetInfo.formKey,
        sheetName: currentSheetInfo.sheetName,
        // formRevision: 화면 값의 기준 날짜. 다른 기기가 먼저 저장했는지 서버가 이것으로 확인합니다.
        formRevision: currentSheetInfo.sourceRevision,
        measurements: collectMeasurements()
    };
    // 구조 버전을 보내면 서버는 양식 구성과 기준 날짜를 따로 확인합니다(예전 양식 문서에는 없음).
    if (currentSheetInfo.structureRevision) payload.structureRevision = currentSheetInfo.structureRevision;
    const semantic = window.BWAReadAdapter.stableStringify({ ...payload, idempotencyKey: null });
    if (pendingSubmission && pendingSubmission.semantic !== semantic) {
        payload.idempotencyKey = createIdempotencyKey();
    }
    pendingSubmission = { idempotencyKey: payload.idempotencyKey, semantic };
    return payload;
}

async function fetchFunctionJson(url, body) {
    const controller = new AbortController();
    const timeout = window.setTimeout(() => controller.abort(), FUNCTION_REQUEST_TIMEOUT_MS);
    try {
        const response = await fetch(url, {
            method: 'POST',
            cache: 'no-store',
            headers: { Accept: 'application/json', 'Content-Type': 'application/json' },
            body: JSON.stringify(body),
            signal: controller.signal
        });
        const payload = await response.json().catch(() => ({}));
        if (!response.ok || payload.ok !== true) {
            throw new Error(payload.error || `HTTP_${response.status}`);
        }
        return payload.result;
    } finally {
        window.clearTimeout(timeout);
    }
}

function sleep(ms) {
    return new Promise((resolve) => window.setTimeout(resolve, ms));
}

async function getSubmissionStatus(idempotencyKey) {
    return fetchFunctionJson(GET_SUBMISSION_URL, { idempotencyKey });
}

// --- 저장 상태 하나 따라가기 ---
// 서버의 저장 문서 하나가 접수 → 오늘 저장값 반영(cached) → Google Sheets 반영(synced) → 엑셀 준비(complete)
// 까지 모두 적어 줍니다. 앱은 이 문서만 따라가며, 엑셀 내려받기 주소도 여기서 받습니다.
const SUBMISSION_STAGES = ['accepted', 'cached', 'synced', 'complete'];

// 예전 서버 응답에는 stage가 없어서 같은 규칙으로 계산합니다.
function submissionStage(status) {
    if (status.stage) return status.stage;
    if (status.status === 'failed' && !status.retryable) return 'failed';
    if (status.status === 'synced') return 'synced';
    if (status.cachedAt) return 'cached';
    return 'accepted';
}

function submissionReached(status, stage) {
    return SUBMISSION_STAGES.indexOf(submissionStage(status)) >= SUBMISSION_STAGES.indexOf(stage);
}

// 엑셀을 기다려도 더 나올 것이 없는 상태: 엑셀 준비가 실패했거나, 예전 서버라 엑셀 결과를 적지 않습니다.
function submissionXlsxSettled(status) {
    if (submissionStage(status) !== 'synced') return false;
    return !status.stage || ['failed', 'queue_failed'].includes(status.xlsxStatus);
}

function submissionFailure(status) {
    const error = new Error(status.errorCode || 'SUBMISSION_SYNC_FAILED');
    error.submissionFailed = true;
    return error;
}

// until 단계에 닿을 때까지 저장 상태를 다시 읽습니다. 그사이 화면이 바뀌면(isCurrent=false) null을 돌려줍니다.
// 상태 확인이 한두 번 실패해도(통신 끊김) 마감 시각까지는 계속 확인합니다.
async function followSubmission(idempotencyKey, initialStatus, {
    until, timeoutMs, isCurrent = () => true, onProgress = null
}) {
    const deadline = Date.now() + timeoutMs;
    let status = initialStatus;
    let lastError = null;
    while (true) {
        if (status) {
            if (submissionStage(status) === 'failed') throw submissionFailure(status);
            if (submissionReached(status, until)) return status;
            if (until === 'complete' && submissionXlsxSettled(status)) return status;
            if (onProgress) onProgress(status, submissionStage(status));
        }
        if (Date.now() >= deadline) {
            throw lastError && !status
                ? lastError
                : new Error(`SUBMISSION_STATUS_TIMEOUT:${status ? submissionStage(status) : 'unknown'}`);
        }
        await sleep(SUBMISSION_POLL_INTERVAL_MS);
        if (!isCurrent()) return null;
        try {
            status = await getSubmissionStatus(idempotencyKey);
            lastError = null;
        } catch (error) {
            lastError = error;
        }
    }
}

function reportSavingProgress(status, stage) {
    if (status.retrying) {
        updateSubmissionStatus(`일시 오류 후 자동 재시도 대기 · ${status.errorCode || '원인 확인 중'}`, 'failed');
    } else if (stage === 'accepted' && status.status === 'caching') {
        updateSubmissionStatus('Firebase에 측정값을 저장하는 중입니다.', 'caching');
    } else {
        updateSubmissionStatus('저장 접수 완료 · 처리 대기 중입니다.', status.status);
    }
}

// 저장 완료 안내 뒤: 같은 저장 문서를 계속 따라가 엑셀이 준비되면 그 파일로 버튼을 바꿉니다.
async function followSavedXlsx(idempotencyKey, cachedStatus, preparationId) {
    const isCurrent = () => preparationId === xlsxPreparationId;
    try {
        const status = await followSubmission(idempotencyKey, cachedStatus, {
            until: 'complete',
            timeoutMs: XLSX_POLL_TIMEOUT_MS,
            isCurrent,
            onProgress: (current, stage) => updateSubmissionStatus(
                stage === 'synced'
                    ? 'Google Sheets 반영 완료 · 엑셀 준비 중'
                    : 'Firebase 저장 완료 · Google Sheets 후속 반영 중',
                stage
            )
        });
        if (!status || !isCurrent()) return;
        if (status.xlsx) {
            renderPreparedXlsx(status.xlsx);
            updateSubmissionStatus('저장 및 XLSX 준비 완료', 'synced');
            return;
        }
        if (!status.stage) {
            // 예전 서버: 엑셀 준비 상태를 따로 확인합니다.
            await prepareXlsxForCurrentRevision({
                reportStatus: true,
                expectedRevision: status.sourceRevisionAfterSync || status.acceptedAt
            });
            return;
        }
        showXlsxRetry();
        updateSubmissionStatus(`저장 완료 · XLSX 준비 실패 · ${status.xlsxErrorCode || status.xlsxStatus}`, 'xlsx-error');
    } catch (error) {
        if (!isCurrent()) return;
        showXlsxRetry();
        if (error.submissionFailed) {
            updateSubmissionStatus(`Google Sheets 반영 실패 · ${error.message}`, 'failed');
            showStatus('Firebase에는 저장했지만 Google Sheets 반영에 실패했습니다.', 'error', 5000);
        } else {
            updateSubmissionStatus('저장 완료 · Google Sheets/XLSX 반영 확인 지연', 'xlsx-error');
            showStatus('Firebase 저장은 완료됐지만 Google Sheets 반영 확인이 지연되고 있습니다.', 'error', 5000);
        }
    }
}

async function submitOrRecover(payload) {
    try {
        return await fetchFunctionJson(SUBMIT_MEASUREMENTS_URL, payload);
    } catch (submitError) {
        updateSubmissionStatus('접수 응답이 불확실하여 같은 요청의 상태를 확인합니다.', 'recovering');
        try {
            const status = await getSubmissionStatus(payload.idempotencyKey);
            return { created: false, status };
        } catch (statusError) {
            if (statusError.message !== 'SUBMISSION_NOT_FOUND') throw submitError;
            return fetchFunctionJson(SUBMIT_MEASUREMENTS_URL, payload);
        }
    }
}

function setSaveButtonBusy(isBusy, label) {
    const button = document.getElementById('saveMeasurements');
    if (!button) return;
    button.disabled = isBusy;
    if (label) button.textContent = label;
}

async function saveMeasurements() {
    let payload;
    try {
        payload = submissionPayload();
        setSaveButtonBusy(true, '저장 중...');
        updateSubmissionStatus('Firestore에 측정값을 접수하는 중입니다.', 'submitting');
        showStatus('저장 중...', 'loading');
        const receipt = await submitOrRecover(payload);
        showStatus('측정값을 반영하고 있습니다...', 'loading');
        const cached = await followSubmission(payload.idempotencyKey, receipt.status, {
            until: 'cached',
            timeoutMs: SUBMISSION_POLL_TIMEOUT_MS,
            onProgress: reportSavingProgress
        });
        pendingSubmission = null;
        setSaveButtonBusy(false, '측정값 저장');
        showStatus('성공적으로 저장하였습니다!', 'success', 3000);
        // 기다리는 동안 홈이나 다른 양식으로 옮겼다면 화면 상태는 건드리지 않습니다.
        if (currentSheetInfo?.formKey !== payload.formKey) return;
        isMeasurementDirty = false;
        currentSheetInfo.hasTodayMeasurementCache = true;
        // 이제 화면 값의 기준은 방금 접수된 저장입니다. 서버의 오늘 저장값 날짜도 이 시각이라,
        // 같은 화면에서 다시 저장해도 '다른 기기가 먼저 저장함'으로 막히지 않습니다.
        // (구조 버전이 없는 예전 양식 문서는 서버가 예전 방식으로 확인하므로 그대로 둡니다.)
        if (currentSheetInfo.structureRevision && cached.acceptedAt) {
            currentSheetInfo.sourceRevision = cached.acceptedAt;
            currentSheetInfo.lastModifiedDate = cached.acceptedAt;
        }
        updateSubmissionStatus(
            'Firebase 저장 완료 · Google Sheets 후속 반영 중',
            'cached'
        );
        // 그사이 다른 양식을 열거나 한 번 더 저장하면 번호가 바뀌어, 이 저장의 따라가기는 멈춥니다.
        const preparationId = markXlsxPending();
        void followSavedXlsx(payload.idempotencyKey, cached, preparationId);
    } catch (error) {
        updateSubmissionStatus(`저장 실패 · GAS 재전송 없음 · ${error.message}`, 'failed');
        setSaveButtonBusy(false, '다시 저장');
        showStatus(`저장 오류: ${saveErrorMessage(error)}`, 'error');
    }
}

// 버전이 맞지 않아 거절된 경우는 사용자가 할 일을 알려 줍니다. 입력한 값은 화면에 그대로 남습니다.
function saveErrorMessage(error) {
    if (error.message === 'STALE_SUBMISSION_FORM_REVISION') {
        return '다른 기기에서 이 양식을 먼저 저장했습니다. 입력값을 확인한 뒤 양식을 다시 불러와 저장해주세요.';
    }
    if (error.message === 'STALE_SUBMISSION_FORM_STRUCTURE') {
        return '양식이 새로 업로드되었습니다. 양식을 다시 불러온 뒤 저장해주세요.';
    }
    if (error.message === 'FIRESTORE_FORM_STATE_REQUIRED') {
        return '방금 업로드한 양식은 목록에서 다시 불러온 뒤 저장해주세요.';
    }
    return error.message;
}

// --- 양식 목록 로드 ---
async function loadFormList() {
    const formSelect = document.getElementById('formSelect');
    const formListStatus = document.getElementById('formListStatus');
    const originalValue = formSelect.value;

    formSelect.disabled = true;
    formListStatus.textContent = '양식 목록 불러오는 중...';
    formListStatus.className = 'loading';

    try {
        const { items: formList } = await window.BWAProductionRead.loadFormList();
        formSelect.disabled = false;
        formSelect.innerHTML = '<option value="">-- 양식을 선택해주세요 --</option>';

        if (formList && formList.length > 0) {
            formList.sort((a, b) => new Date(b.lastModifiedDate) - new Date(a.lastModifiedDate));
            formList.forEach(form => {
                const option = document.createElement('option');
                option.value = form.sheetName;
                const cleanName = (form.displayName || form.sheetName).split('_')[0];
                option.textContent = `${cleanName} (수정: ${formatDateForDisplay(form.lastModifiedDate)})`;
                option.dataset.displayName = cleanName;
                option.dataset.lastModifiedDate = form.lastModifiedDate;
                option.dataset.spreadsheetId = form.spreadsheetId;
                if (form.formKey) option.dataset.formKey = form.formKey;
                formSelect.appendChild(option);
            });
            formSelect.value = originalValue;
            formListStatus.textContent = '양식 목록 로드 완료.';
            formListStatus.className = 'success';
        } else {
            formListStatus.textContent = '저장된 양식이 없습니다.';
            formListStatus.className = '';
        }
        updateFavoriteButtons();

    } catch (error) {
        renderListFailure(error);
        updateFavoriteButtons();
    }
}

async function loadSelectedForm() {
    if (isMeasurementDirty && !confirm('변경사항이 저장되지 않았습니다. 이동하시겠습니까?')) {
        document.getElementById('formSelect').value = currentSheetInfo ? currentSheetInfo.sheetName : '';
        return;
    }
    xlsxPreparationId += 1;

    const formSelect = document.getElementById('formSelect');
    const selectedOption = formSelect.options[formSelect.selectedIndex];
    const sheetName = selectedOption.value;
    const formContainer = document.getElementById('dynamicFormContainer');

    // 양식 선택이 없을 경우 (또는 홈 버튼 클릭 시) 초기 화면으로 복귀
    if (!sheetName) {
        selectedFormRequestId += 1;
        renderFormMessage('메뉴(☰)를 열어 새 양식을 업로드하거나 기존 양식을 선택해주세요.');
        setHomeOnlyElementsVisible(true);

        currentSheetInfo = null;
        updateHomeButtonVisibility();

        // [Issue 2 Fix] 홈 복귀 시 dirty flag 초기화
        isMeasurementDirty = false;

        // [Issue 4 Fix] 홈 상태 히스토리 추가 (이동 확정 시점)
        addHomeStateToHistory();

        closeMenu();
        // 저장 등으로 바뀐 수정일이 목록에 보이도록 홈에 올 때마다 목록을 새로 받습니다.
        void loadFormList();
        return;
    }

    const requestId = ++selectedFormRequestId;
    currentSheetInfo = null;
    pendingSubmission = null;
    preparedDownload = null;
    setHomeOnlyElementsVisible(false);
    updateHomeButtonVisibility();
    showStatus(`${sheetName} 로드 중...`, 'loading');
    isMeasurementDirty = false;
    closeMenu();

    try {
        const {
            rows: formData, dailyCache, formKey, structureRevision, baseRevision
        } = await window.BWAProductionRead.loadForm(
            sheetName,
            {
                formKey: selectedOption.dataset.formKey || null,
                sheetName,
                displayName: selectedOption.dataset.displayName,
                lastModifiedDate: selectedOption.dataset.lastModifiedDate,
                spreadsheetId: selectedOption.dataset.spreadsheetId
            }
        );
        if (requestId !== selectedFormRequestId) return;

        // 목록의 날짜가 아니라 실제로 읽은 양식(과 오늘 저장값)의 버전을 기준으로 삼습니다.
        currentSheetInfo = {
            spreadsheetId: selectedOption.dataset.spreadsheetId,
            formKey: formKey || selectedOption.dataset.formKey || null,
            sheetName: sheetName,
            displayName: selectedOption.dataset.displayName,
            lastModifiedDate: baseRevision,
            hasTodayMeasurementCache: Boolean(dailyCache),
            sourceRevision: baseRevision,
            structureRevision,
            rowCount: formData.length
        };

        if (formData && formData.length > 0) {
            createDynamicForm(formData, currentSheetInfo.displayName);
            showStatus('로드 완료', 'success', 3000);
            updateHomeButtonVisibility();
        } else {
            renderFormError('데이터가 없습니다.', loadSelectedForm);
            setHomeOnlyElementsVisible(true);
        }

    } catch (error) {
        if (requestId !== selectedFormRequestId) return;
        const message = `폼 로딩 오류: ${error.message}`;
        renderFormError(message, loadSelectedForm);
        showStatus(message, 'error');
        // 에러 발생 시에도 안전하게 초기화
        currentSheetInfo = null;
        setHomeOnlyElementsVisible(true);
        updateHomeButtonVisibility();
    }
}

// --- 즐겨찾기 로직 ---
function initializeFavorites() {
    favorites = getFromStorage('favorites') || {};
    document.getElementById('favoritesSection').addEventListener('click', handleFavoriteClick);
    initializeFavoriteLongPress();

    // [복원] 홈버튼 이벤트 리스너
    const homeBtn = document.getElementById('homeBtn');
    if (homeBtn) {
        homeBtn.addEventListener('click', function () {
            if (isMapViewActive) {
                if (window.history.state?.page === 'map') window.history.back();
                else closeMapView();
                return;
            }
            document.getElementById('formSelect').value = '';
            // [Issue 4 Fix] 여기서 상태를 초기화하지 않고 loadSelectedForm에 위임
            // currentSheetInfo = null; 
            loadSelectedForm();
            // updateHomeButtonVisibility();
            // addHomeStateToHistory();
        });
    }
}

function updateFavoriteButtons() {
    for (let i = 1; i <= 3; i++) {
        const btn = document.getElementById(`favBtn${i}`);
        if (favorites[i]) {
            btn.textContent = favorites[i].displayName;
            btn.classList.add('registered');
            btn.disabled = false;
        } else {
            btn.textContent = '비어있음';
            btn.classList.remove('registered');
            btn.disabled = false;
        }
    }
}

function handleFavoriteClick(e) {
    if (!e.target.matches('.fav-button')) return;
    const favId = e.target.dataset.favId;

    if (favorites[favId]) {
        // 로드
        const fav = favorites[favId];
        const formSelect = document.getElementById('formSelect');
        // Select option logic simliar to original
        let opt = [...formSelect.options].find(o => o.value === fav.sheetName);
        if (!opt) opt = [...formSelect.options].find(o => (o.dataset.displayName) === fav.displayName);

        if (opt) {
            formSelect.value = opt.value;
            loadSelectedForm();
        } else {
            // 방금 등록한 양식은 목록 반영이 몇 초 늦을 수 있어, 한 번 다시 받아 본 뒤에만 지웁니다.
            showStatus('양식 목록을 다시 확인하는 중...', 'loading');
            loadFormList().then(() => {
                const retry = [...formSelect.options].find(o => o.value === fav.sheetName);
                if (retry) {
                    formSelect.value = retry.value;
                    loadSelectedForm();
                    return;
                }
                showStatus('즐겨찾기 된 양식을 찾을 수 없어 초기화합니다.', 'error');
                delete favorites[favId];
                saveToStorage('favorites', favorites);
                updateFavoriteButtons();
            });
        }
    } else {
        // 등록
        if (currentSheetInfo && currentSheetInfo.sheetName) {
            if (confirm(`현재 양식 '${currentSheetInfo.displayName}'를 이 즐겨찾기에 등록하시겠습니까?`)) {
                favorites[favId] = { sheetName: currentSheetInfo.sheetName, displayName: currentSheetInfo.displayName };
                saveToStorage('favorites', favorites);
                updateFavoriteButtons();
                showStatus(`'${currentSheetInfo.displayName}'가 즐겨찾기에 등록되었습니다.`, 'success', 3000);
            }
        } else {
            // [복원] 양식이 로드되지 않았을 경우, 선택 팝업을 띄움
            promptForFavoriteSelection(favId);
        }
    }
}

// 등록된 즐겨찾기를 길게 누르면(또는 우클릭) '즐겨찾기 변경' 팝업을 띄웁니다.
const FAV_LONG_PRESS_MS = 500;
let favLongPress = { timer: null, favId: null, x: 0, y: 0, fired: false };

function initializeFavoriteLongPress() {
    const section = document.getElementById('favoritesSection');

    function cancelPress() {
        clearTimeout(favLongPress.timer);
        favLongPress.timer = null;
    }

    function fireLongPress(favId) {
        cancelPress();
        if (favLongPress.fired) return;
        favLongPress.fired = true;
        if (navigator.vibrate) navigator.vibrate(30);
        promptForFavoriteSelection(favId, true);
    }

    section.addEventListener('pointerdown', (e) => {
        const btn = e.target.closest('.fav-button');
        favLongPress.fired = false;
        if (!btn || btn.disabled || !favorites[btn.dataset.favId]) return;
        if (e.pointerType === 'mouse' && e.button !== 0) return;
        favLongPress.favId = btn.dataset.favId;
        favLongPress.x = e.clientX;
        favLongPress.y = e.clientY;
        cancelPress();
        favLongPress.timer = setTimeout(() => fireLongPress(favLongPress.favId), FAV_LONG_PRESS_MS);
    });
    section.addEventListener('pointermove', (e) => {
        if (!favLongPress.timer) return;
        if (Math.abs(e.clientX - favLongPress.x) > 10 || Math.abs(e.clientY - favLongPress.y) > 10) cancelPress();
    });
    ['pointerup', 'pointercancel', 'pointerleave'].forEach((type) => section.addEventListener(type, cancelPress));

    // 모바일 길게 누르기 메뉴·데스크톱 우클릭: 기본 메뉴 대신 변경 팝업
    section.addEventListener('contextmenu', (e) => {
        const btn = e.target.closest('.fav-button');
        if (!btn) return;
        e.preventDefault();
        if (favorites[btn.dataset.favId] && !btn.disabled) fireLongPress(btn.dataset.favId);
    });

    // 길게 누른 뒤 손을 뗄 때 생기는 click은 양식 열기로 처리하지 않습니다.
    section.addEventListener('click', (e) => {
        if (favLongPress.fired && e.target.closest('.fav-button')) {
            e.stopImmediatePropagation();
            e.preventDefault();
            favLongPress.fired = false;
        }
    }, true);
}

function promptForFavoriteSelection(favId, isChange = false) {
    const formSelect = document.getElementById('formSelect');
    if (formSelect.options.length <= 1) {
        showStatus('등록할 양식이 없습니다. 먼저 새 양식을 업로드해주세요.', 'error', 3000);
        return;
    }
    if (document.querySelector('.fav-modal-content')) return;

    const current = isChange ? favorites[favId] : null;

    const overlay = document.createElement('div');
    overlay.className = 'fav-modal-overlay';

    const modal = document.createElement('div');
    modal.className = 'fav-modal-content';

    modal.innerHTML = `
            <h4>${isChange ? '즐겨찾기 변경' : '즐겨찾기 등록'}</h4>
            <p>${isChange
            ? `현재: <strong>${escapeHtml(current?.displayName || '')}</strong><br>바꿀 양식을 선택하면 바로 변경됩니다.`
            : '이 슬롯에 등록할 양식을 선택하면 바로 등록됩니다.'}</p>
            <select id="favModalSelect">
                <option value="" disabled selected>양식을 선택하세요</option>
            </select>
            <div class="fav-modal-buttons">
                <button id="favModalCancel">취소</button>
            </div>
        `;

    document.body.appendChild(overlay);
    document.body.appendChild(modal);

    const modalSelect = document.getElementById('favModalSelect');
    for (let i = 1; i < formSelect.options.length; i++) {
        const clonedOption = formSelect.options[i].cloneNode(true);
        const cleanName = clonedOption.dataset.displayName || clonedOption.textContent.split(' (')[0];
        clonedOption.textContent = cleanName; // 팝업에서는 수정 날짜 없이 깔끔한 이름만 보여줌
        clonedOption.selected = false;
        if (current && clonedOption.value === current.sheetName) {
            clonedOption.textContent = `${cleanName} (현재)`;
            clonedOption.disabled = true;
        }
        modalSelect.appendChild(clonedOption);
    }
    modalSelect.selectedIndex = 0;

    function closeModal() {
        overlay.remove();
        modal.remove();
    }

    // 항목을 고르는 순간 등록(변경)하고 닫습니다.
    modalSelect.addEventListener('change', function () {
        const selectedOption = modalSelect.options[modalSelect.selectedIndex];
        if (!selectedOption || !selectedOption.value) return;
        const sheetName = selectedOption.value;
        const displayName = selectedOption.dataset.displayName || sheetName;

        favorites[favId] = { sheetName, displayName };
        saveToStorage('favorites', favorites);
        updateFavoriteButtons();
        showStatus(isChange
            ? `즐겨찾기 ${favId}번이 '${displayName}'(으)로 변경되었습니다.`
            : `'${displayName}'가 즐겨찾기에 등록되었습니다.`, 'success', 3000);
        closeModal();
    });

    document.getElementById('favModalCancel').onclick = closeModal;
    // 길게 누르기로 열면 손을 뗄 때의 click이 바깥(overlay)으로 들어올 수 있어,
    // overlay에서 새로 시작한 터치만 닫기로 처리합니다.
    let overlayPressed = false;
    overlay.addEventListener('pointerdown', () => { overlayPressed = true; });
    overlay.addEventListener('click', () => { if (overlayPressed) closeModal(); });
}

// --- 유효성 검사 로직 (Validation) ---
async function loadValidationData(uniqueIds) {
    try {
        // uniqueIds array to JSON
        const data = await callApi('getValidationDataFromDB', 'GET', { uniqueIds: JSON.stringify(uniqueIds) });
        validationData = data;
    } catch (e) { console.error(e); }
}

function validateInputValue(input) {
    const val = parseFloat(input.value);
    const uid = input.dataset.uniqueId;
    if (!uid || isNaN(val)) return;

    const info = validationData[uid];
    if (!info) return;

    if ((info.minValue && val < info.minValue) || (info.maxValue && val > info.maxValue)) {
        showValidationWarning(input, val, info.minValue, info.maxValue, info.recentValue, info.recentDate);
    }
}

function showValidationWarning(input, value, min, max, recentVal, recentDate) {
    // [Issue 1 Fix] DOM 요소 직접 생성 및 연결 방식으로 데드락 방지
    const overlay = document.createElement('div');
    overlay.className = 'validation-modal-overlay';
    // 오버레이 클릭 시 닫기
    overlay.onclick = closeModal;

    const modal = document.createElement('div');
    modal.className = 'validation-modal-content';

    const recentValueText = recentVal ? recentVal : '없음';

    // 내용 구성 (버튼 제외)
    modal.innerHTML = `<h4>⚠️ 범위 경고</h4>
          <p>입력값이 유효범위를 벗어납니다.</p>
          <p>${recentDate || ''} 값: ${recentValueText}<br>현재 값: ${value}</p>`;

    // 버튼 컨테이너 생성
    const btnContainer = document.createElement('div');
    btnContainer.className = 'validation-modal-buttons';

    // "수정" 버튼 (값 지우고 포커스)
    const btnYes = document.createElement('button');
    btnYes.className = 'primary';
    btnYes.textContent = '수정';
    btnYes.onclick = function () {
        input.value = '';
        input.focus();
        closeModal();
    };

    // "무시하기" 버튼 (값 유지)
    const btnNo = document.createElement('button');
    btnNo.textContent = '무시하기';
    btnNo.onclick = function () {
        closeModal();
    };

    btnContainer.appendChild(btnYes);
    btnContainer.appendChild(btnNo);
    modal.appendChild(btnContainer);

    document.body.appendChild(overlay);
    document.body.appendChild(modal);

    function closeModal() {
        if (overlay.parentNode) document.body.removeChild(overlay);
        if (modal.parentNode) document.body.removeChild(modal);
    }
}

// --- 유틸리티 ---
function formatDateForDisplay(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    return `${d.getMonth() + 1}/${d.getDate()}`;
}
function updateHomeButtonVisibility() {
    const homeBtn = document.getElementById('homeBtn');
    if (homeBtn && (currentSheetInfo || isMapViewActive)) homeBtn.classList.add('visible');
    else if (homeBtn) homeBtn.classList.remove('visible');
}
function addHomeStateToHistory() {
    const url = new URL(window.location.href);
    url.searchParams.set('page', 'home');
    window.history.pushState({ page: 'home' }, 'Home', url);
}

function pushMapStateToHistory() {
    const url = new URL(window.location.href);
    url.searchParams.set('page', 'map');
    window.history.pushState({ page: 'map' }, 'Map', url);
}

// --- 로컬 스토리지 관련 헬퍼함수 추가 ---
// 순서 저장 키 생성
function getOrderStorageKey(sheetName) {
    return `itemOrder_${sheetName}`;
}

// --- 소수점 자리수 ---
// 기본값은 양식(J열 '소수점' 또는 측정위치·내역·단위 규칙)에서 오고,
// 정렬 화면에서 바꾼 값은 이 기기(localStorage)에만 저장됩니다.
const MAX_DECIMAL_PLACES = 6;

function getDecimalStorageKey(sheetName) {
    return `decimalPlaces_${sheetName}`;
}

function decimalRowKey(row) {
    return row.uniqueId ? `id:${row.uniqueId}` : `pair:${row.location || ''}|${row.item || ''}`;
}

function normalizeDecimalPlacesValue(value) {
    if (value === null || value === undefined || String(value).trim() === '') return null;
    const places = Number(value);
    return Number.isInteger(places) && places >= 0 && places <= MAX_DECIMAL_PLACES ? places : null;
}

function getDecimalOverrides(sheetName) {
    const saved = getFromStorage(getDecimalStorageKey(sheetName));
    return saved && typeof saved === 'object' && !Array.isArray(saved) ? saved : {};
}

function saveDecimalOverride(sheetName, rowKey, places) {
    const overrides = getDecimalOverrides(sheetName);
    if (places === null) delete overrides[rowKey];
    else overrides[rowKey] = places;

    if (Object.keys(overrides).length) saveToStorage(getDecimalStorageKey(sheetName), overrides);
    else localStorage.removeItem(getDecimalStorageKey(sheetName));
}

// 측정값 입력칸에 적용할 자리수: 이 기기 설정 > 양식 기본값 > 없음(입력한 그대로)
function effectiveDecimalPlaces(input) {
    const custom = normalizeDecimalPlacesValue(input.dataset.decimalCustom);
    if (custom !== null) return custom;
    return normalizeDecimalPlacesValue(input.dataset.decimalDefault);
}

// "23.8" + 2자리 -> "23.80". 숫자가 아니거나 자리수가 없으면 그대로 둡니다.
// toFixed의 이진수 오차(1.005 -> "1.00")를 피하려고 지수 표기로 반올림합니다.
function formatDecimalText(text, places) {
    const trimmed = String(text ?? '').trim();
    if (!trimmed || places === null) return trimmed;
    const numeric = Number(trimmed);
    if (!Number.isFinite(numeric)) return trimmed;
    const sign = numeric < 0 ? -1 : 1;
    const rounded = sign * Number(Math.round(Number(`${Math.abs(numeric)}e${places}`)) + `e-${places}`);
    const result = Number.isFinite(rounded) ? rounded.toFixed(places) : numeric.toFixed(places);
    return result === `-${(0).toFixed(places)}` ? (0).toFixed(places) : result;
}

// 측정값 입력칸의 값을 자리수에 맞춰 다시 씁니다. 값이 바뀌면 true
function applyDecimalFormatting(input) {
    const formatted = formatDecimalText(input.value, effectiveDecimalPlaces(input));
    if (formatted === input.value) return false;
    input.value = formatted;
    return true;
}

function decimalSourceLabel(source) {
    if (source === 'form') return '양식';
    if (source === 'auto') return '자동';
    return '';
}

// --- 소수점 자리수 선택 (정렬 화면) ---
// 줄마다 지금 자리수를 보여주는 버튼이 있고, 누르면 화면 가운데에 큰 휠이 열립니다.
// 큰 휠을 위아래로 끌어 고릅니다(한 칸 64px, 손가락과 1:1). 바깥이나 '완료'를 누르면 닫힙니다.
// 페이지를 스크롤하거나 줄을 스칠 때 값이 바뀌지 않도록 작은 휠은 두지 않습니다.
// 고르는 범위는 0~3자리이고, 기본값이 없는 항목은 맨 위에 '-'(입력한 그대로)가 붙습니다.
// 양식 기본값이나 예전 설정이 3자리를 넘으면 그 값도 넣어 잃지 않게 합니다.
const DECIMAL_WHEEL_MAX = 3;
const DECIMAL_WHEEL_NONE = '';
const DECIMAL_PICKER_ITEM_PX = 64;          // = style.css .decimal-zoom --zoom-item
const DECIMAL_DRAG_TAP_PX = 6;              // 이보다 적게 움직이면 끌기가 아니라 누르기
const DECIMAL_DRAG_RUBBER = 0.3;            // 끝을 넘겨 끌 때 저항
const DECIMAL_FLING_MS = 180;               // 손을 뗄 때 속도를 얼마나 앞으로 내다볼지
const DECIMAL_SNAP_MIN_MS = 200;
const DECIMAL_SNAP_MAX_MS = 420;
let decimalPicker = null;                   // 열려 있는 큰 휠의 상태

function decimalWheelValues(measurementInput) {
    const defaultPlaces = normalizeDecimalPlacesValue(measurementInput.dataset.decimalDefault);
    const customPlaces = normalizeDecimalPlacesValue(measurementInput.dataset.decimalCustom);
    const values = [];
    for (let places = 0; places <= DECIMAL_WHEEL_MAX; places += 1) values.push(places);
    [defaultPlaces, customPlaces].forEach((places) => {
        if (places !== null && !values.includes(places)) values.push(places);
    });
    values.sort((a, b) => a - b);
    return defaultPlaces === null ? [DECIMAL_WHEEL_NONE, ...values] : values;
}

function currentWheelValue(measurementInput) {
    const places = effectiveDecimalPlaces(measurementInput);
    return places === null ? DECIMAL_WHEEL_NONE : places;
}

function decimalValueLabel(value) {
    return value === DECIMAL_WHEEL_NONE ? '-' : String(value);
}

function decimalItemName(measurementInput) {
    return `${measurementInput.dataset.location || ''} ${measurementInput.dataset.item || ''}`.trim();
}

// 버튼 글자 = 지금 자리수. 기본값과 다른 이 기기 설정이면 파란색.
function updateDecimalButton(button, measurementInput) {
    const defaultPlaces = normalizeDecimalPlacesValue(measurementInput.dataset.decimalDefault);
    const customPlaces = normalizeDecimalPlacesValue(measurementInput.dataset.decimalCustom);
    const isCustom = customPlaces !== null && customPlaces !== defaultPlaces;
    const value = currentWheelValue(measurementInput);
    const sourceLabel = decimalSourceLabel(measurementInput.dataset.decimalSource);
    const defaultText = defaultPlaces === null
        ? '기본값 없음(입력한 그대로 저장)'
        : `기본값 ${defaultPlaces}자리${sourceLabel ? ` (${sourceLabel})` : ''}`;

    button.textContent = decimalValueLabel(value);
    button.classList.toggle('is-custom', isCustom);
    button.title = isCustom ? `이 기기 설정 ${customPlaces}자리 · ${defaultText}` : defaultText;
    button.setAttribute('aria-label',
        `${decimalItemName(measurementInput)} 소수점 자리수 ${value === DECIMAL_WHEEL_NONE ? '입력한 그대로' : `${value}자리`}, 눌러서 바꾸기`);
}

function createDecimalSetting(measurementInput) {
    const wrapper = document.createElement('div');
    wrapper.className = 'decimal-setting';

    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'decimal-button';
    button.setAttribute('aria-haspopup', 'dialog');
    updateDecimalButton(button, measurementInput);
    button.addEventListener('click', () => openDecimalPicker(measurementInput, button));

    wrapper.appendChild(button);
    return wrapper;
}

// 가운데에 온 칸(아직 정해지지 않은 값)을 기준으로 미리보기를 보여줍니다.
function decimalPickerCaption(measurementInput, places) {
    if (places === null) return '입력한 그대로 저장';
    const sample = formatDecimalText(measurementInput.value || '0', places);
    return places === 0 ? `정수로 저장 · 예) ${sample}` : `소수점 ${places}자리 · 예) ${sample}`;
}

function openDecimalPicker(measurementInput, button) {
    closeDecimalPicker();
    const values = decimalWheelValues(measurementInput);
    const startIndex = Math.max(0, values.indexOf(currentWheelValue(measurementInput)));

    const backdrop = document.createElement('div');
    backdrop.className = 'decimal-picker-backdrop';

    const card = document.createElement('div');
    card.id = 'decimalWheelZoom';
    card.className = 'decimal-zoom decimal-picker';
    card.tabIndex = -1;
    card.setAttribute('role', 'dialog');
    card.setAttribute('aria-modal', 'true');
    card.setAttribute('aria-label', `${decimalItemName(measurementInput)} 소수점 자리수`);

    const title = document.createElement('div');
    title.className = 'decimal-zoom-title';
    title.textContent = decimalItemName(measurementInput);

    const windowBox = document.createElement('div');
    windowBox.className = 'decimal-zoom-window';
    const track = document.createElement('div');
    track.className = 'decimal-zoom-track';
    values.forEach((value) => {
        const item = document.createElement('div');
        item.className = 'decimal-zoom-item';
        item.textContent = decimalValueLabel(value);
        track.appendChild(item);
    });
    windowBox.appendChild(track);

    const caption = document.createElement('div');
    caption.className = 'decimal-zoom-caption';

    const doneButton = document.createElement('button');
    doneButton.type = 'button';
    doneButton.className = 'decimal-picker-done';
    doneButton.textContent = '완료';

    card.appendChild(title);
    card.appendChild(windowBox);
    card.appendChild(caption);
    card.appendChild(doneButton);
    document.body.appendChild(backdrop);
    document.body.appendChild(card);

    const picker = {
        input: measurementInput,
        button,
        values,
        backdrop,
        card,
        track,
        caption,
        position: startIndex,
        target: null,
        frame: 0,
        fallback: 0
    };
    decimalPicker = picker;

    backdrop.addEventListener('click', closeDecimalPicker);
    doneButton.addEventListener('click', closeDecimalPicker);
    bindDecimalPickerDrag(picker, windowBox);

    // PC 마우스 휠: 한 번 굴릴 때 한 칸. 빠르게 여러 번 굴리면 이어서 굴러갑니다.
    // (터치패드의 잘게 나뉜 움직임은 모아서 한 칸으로 셉니다.)
    let wheelDelta = 0;
    card.addEventListener('wheel', (event) => {
        event.preventDefault();
        wheelDelta += event.deltaMode === 1 ? event.deltaY * 16 : event.deltaY;
        if (Math.abs(wheelDelta) < 40) return;
        const step = wheelDelta > 0 ? 1 : -1;
        wheelDelta = 0;
        stepDecimalPicker(picker, step);
    }, { passive: false });
    backdrop.addEventListener('wheel', (event) => event.preventDefault(), { passive: false });

    card.addEventListener('keydown', (event) => {
        if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
            event.preventDefault();
            stepDecimalPicker(picker, event.key === 'ArrowDown' ? 1 : -1);
        } else if (event.key === 'Escape' || event.key === 'Enter') {
            event.preventDefault();
            closeDecimalPicker();
        }
    });

    setPickerPosition(picker, startIndex);
    card.focus({ preventScroll: true });
}

// 큰 휠을 position 칸(소수 포함) 위치로 그립니다. 가운데에 가까울수록 크고 진하게 이어서 바뀝니다.
function setPickerPosition(picker, position) {
    picker.position = position;
    picker.track.style.transform = `translateY(${-position * DECIMAL_PICKER_ITEM_PX}px)`;
    const nearest = Math.max(0, Math.min(picker.values.length - 1, Math.round(position)));
    picker.track.querySelectorAll('.decimal-zoom-item').forEach((item, index) => {
        const distance = Math.min(1, Math.abs(index - position));
        item.style.transform = `scale(${1.4 - 0.4 * distance})`;
        item.style.opacity = String(1 - 0.55 * distance);
        item.classList.toggle('is-current', index === nearest);
    });
    const value = picker.values[nearest];
    const places = value === DECIMAL_WHEEL_NONE ? null : value;
    const defaultPlaces = normalizeDecimalPlacesValue(picker.input.dataset.decimalDefault);
    picker.card.classList.toggle('is-custom', places !== defaultPlaces);
    picker.caption.textContent = decimalPickerCaption(picker.input, places);
}

function stopPickerAnimation(picker) {
    if (picker.frame) cancelAnimationFrame(picker.frame);
    window.clearTimeout(picker.fallback);
    picker.frame = 0;
    picker.target = null;
}

function commitPickerIndex(picker, index) {
    const value = picker.values[index];
    if (value === undefined) return;
    const places = value === DECIMAL_WHEEL_NONE ? null : value;
    if (places !== effectiveDecimalPlaces(picker.input)) setDecimalCustom(picker.input, places);
}

// 현재 위치에서 index 칸까지 감속하며 굴러간 뒤 그 값으로 정합니다.
function animatePickerTo(picker, index) {
    const target = Math.max(0, Math.min(picker.values.length - 1, index));
    stopPickerAnimation(picker);
    const from = picker.position;
    const distance = Math.abs(target - from);
    const duration = Math.min(DECIMAL_SNAP_MAX_MS, DECIMAL_SNAP_MIN_MS + distance * 80);
    picker.target = target;
    const startedAt = performance.now();
    const finish = () => {
        if (picker.frame) cancelAnimationFrame(picker.frame);
        window.clearTimeout(picker.fallback);
        picker.frame = 0;
        picker.target = null;
        if (decimalPicker !== picker) return;
        setPickerPosition(picker, target);
        commitPickerIndex(picker, target);
    };
    const step = (now) => {
        const t = Math.min(1, (now - startedAt) / duration);
        if (t >= 1 || decimalPicker !== picker) {
            finish();
            return;
        }
        const eased = 1 - Math.pow(1 - t, 3);
        setPickerPosition(picker, from + (target - from) * eased);
        picker.frame = requestAnimationFrame(step);
    };
    if (distance < 0.001) {
        finish();
        return;
    }
    // 화면이 가려져 애니메이션 프레임이 멈춰도 값은 정해지도록 시간이 지나면 끝냅니다.
    picker.fallback = window.setTimeout(finish, duration + 150);
    picker.frame = requestAnimationFrame(step);
}

// 누르기·마우스 휠·방향키: 지금 가고 있는 칸(없으면 현재 칸)에서 한 칸씩 굴립니다.
function stepDecimalPicker(picker, step) {
    const from = picker.target ?? Math.round(picker.position);
    animatePickerTo(picker, from + step);
}

// 큰 휠 끌기. 64px(한 칸) 끌면 한 칸 넘어가고, 손을 떼면 그때의 속도를 반영해
// 가장 가까운 칸으로 감속하며 멈춥니다. 위·아래 숫자를 누르면 그 칸으로 갑니다.
function bindDecimalPickerDrag(picker, windowBox) {
    let drag = null;

    windowBox.addEventListener('pointerdown', (event) => {
        if (event.button > 0) return;
        stopPickerAnimation(picker);
        drag = {
            pointerId: event.pointerId,
            startY: event.clientY,
            startPosition: picker.position,
            // 포인터를 붙잡으면 pointerup의 대상이 이 칸 자체가 되므로, 누른 숫자는 여기서 기억합니다.
            downItem: event.target.closest?.('.decimal-zoom-item') || null,
            moved: false,
            samples: [{ time: event.timeStamp, position: picker.position }]
        };
        try { windowBox.setPointerCapture(event.pointerId); } catch (error) { /* 이미 끝난 포인터면 무시 */ }
    });

    windowBox.addEventListener('pointermove', (event) => {
        if (!drag || event.pointerId !== drag.pointerId) return;
        const dy = drag.startY - event.clientY;
        if (!drag.moved && Math.abs(dy) < DECIMAL_DRAG_TAP_PX) return;
        drag.moved = true;
        event.preventDefault();
        const last = picker.values.length - 1;
        let position = drag.startPosition + dy / DECIMAL_PICKER_ITEM_PX;
        if (position < 0) position *= DECIMAL_DRAG_RUBBER;
        else if (position > last) position = last + (position - last) * DECIMAL_DRAG_RUBBER;
        setPickerPosition(picker, position);
        drag.samples.push({ time: event.timeStamp, position });
        while (drag.samples.length > 2 && event.timeStamp - drag.samples[0].time > 100) drag.samples.shift();
    });

    const endDrag = (event) => {
        if (!drag || event.pointerId !== drag.pointerId) return;
        const finished = drag;
        drag = null;
        try { windowBox.releasePointerCapture(event.pointerId); } catch (error) { /* 이미 놓인 포인터면 무시 */ }
        if (!finished.moved) {
            const items = Array.from(picker.track.querySelectorAll('.decimal-zoom-item'));
            const index = finished.downItem ? items.indexOf(finished.downItem) : -1;
            animatePickerTo(picker, event.type === 'pointerup' && index >= 0 ? index : Math.round(picker.position));
            return;
        }
        const first = finished.samples[0];
        const lastSample = finished.samples[finished.samples.length - 1];
        const elapsed = lastSample.time - first.time;
        // 멈춰 있다가 손을 떼면(마지막 움직임이 80ms 넘게 지남) 튕기지 않고 가장 가까운 칸에 섭니다.
        const paused = event.timeStamp - lastSample.time > 80;
        const velocity = !paused && elapsed > 0 ? (lastSample.position - first.position) / elapsed : 0; // 칸/ms
        animatePickerTo(picker, Math.round(picker.position + velocity * DECIMAL_FLING_MS));
    };
    windowBox.addEventListener('pointerup', endDrag);
    windowBox.addEventListener('pointercancel', endDrag);
}

// 큰 휠을 닫습니다. 굴러가는 중이면 가던 칸으로 정하고 닫습니다.
function closeDecimalPicker() {
    const picker = decimalPicker;
    if (!picker) return;
    const pendingTarget = picker.target;
    stopPickerAnimation(picker);
    decimalPicker = null;
    if (pendingTarget !== null) commitPickerIndex(picker, pendingTarget);
    picker.backdrop.remove();
    picker.card.remove();
    if (picker.button.isConnected) picker.button.focus({ preventScroll: true });
}

// 이 기기의 자리수 설정을 바꾸고(null이면 기본값으로), 정렬 화면의 칸과 측정값 표시를 맞춥니다.
// restoreText를 주면 반올림 전 원래 입력값을 다시 넣고 새 자리수로 맞춥니다.
function setDecimalCustom(measurementInput, places, restoreText = null) {
    const defaultPlaces = normalizeDecimalPlacesValue(measurementInput.dataset.decimalDefault);
    // 기본값과 같은 숫자를 넣으면 따로 저장하지 않고 기본값을 따르게 합니다.
    const custom = places === defaultPlaces ? null : places;
    if (custom === null) delete measurementInput.dataset.decimalCustom;
    else measurementInput.dataset.decimalCustom = String(custom);

    if (currentSheetInfo) {
        saveDecimalOverride(currentSheetInfo.sheetName, measurementInput.dataset.decimalKey, custom);
    }

    // 정렬 화면의 자리수 버튼 글자·색을 맞춥니다 (큰 휠은 열 때마다 값 목록을 새로 만듭니다).
    const decimalButton = measurementInput.closest('.form-group')?.querySelector('.decimal-button');
    if (decimalButton) updateDecimalButton(decimalButton, measurementInput);

    const before = measurementInput.value;
    if (restoreText !== null) measurementInput.value = restoreText;
    applyDecimalFormatting(measurementInput);
    if (measurementInput.value !== before) {
        measurementInput.dispatchEvent(new Event('input', { bubbles: true }));
    }
}

// --- 기본 자리수보다 길게 입력했을 때 안내 ---
// 예: 기본 1자리인 항목에 23.45를 넣으면 23.5로 반올림되므로, 이 기기에서 2자리로 바꿀 수 있다고 알려줍니다.
// 자리가 모자란 입력(108 -> 108.0)은 값이 바뀌지 않으므로 안내하지 않습니다.
const DECIMAL_HINT_DURATION_MS = 9000;
let decimalHintTimer = null;
const dismissedDecimalHints = new Set();

function countTypedDecimalPlaces(text) {
    const match = String(text ?? '').trim().match(/^[-+]?\d*\.(\d+)$/);
    return match ? match[1].length : 0;
}

function hideDecimalHint() {
    window.clearTimeout(decimalHintTimer);
    document.getElementById('decimalHint')?.remove();
}

function showDecimalHint(measurementInput, typedText, typedPlaces, appliedPlaces) {
    const hintKey = `${currentSheetInfo?.sheetName || ''}|${measurementInput.dataset.decimalKey}`;
    if (dismissedDecimalHints.has(hintKey)) return;
    hideDecimalHint();

    const isCustom = normalizeDecimalPlacesValue(measurementInput.dataset.decimalCustom) !== null;
    const itemName = `${measurementInput.dataset.location || ''} ${measurementInput.dataset.item || ''}`.trim();

    const hint = document.createElement('div');
    hint.id = 'decimalHint';
    hint.className = 'decimal-hint';
    hint.setAttribute('role', 'status');

    const message = document.createElement('p');
    message.className = 'decimal-hint-message';
    const title = document.createElement('strong');
    title.textContent = itemName;
    message.appendChild(title);
    message.appendChild(document.createTextNode(
        ` 항목은 ${isCustom ? '이 기기 설정' : '기본'} 소수점이 ${appliedPlaces}자리라 ` +
        `${typedText} → ${measurementInput.value}(으)로 저장됩니다.`
    ));
    const sub = document.createElement('span');
    sub.className = 'decimal-hint-sub';
    sub.textContent = '자리수는 ⇅ 정렬 화면의 소수점 자리수 칸에서 이 기기만 따로 바꿀 수 있어요.';
    message.appendChild(sub);

    const actions = document.createElement('div');
    actions.className = 'decimal-hint-actions';
    const applyButton = document.createElement('button');
    applyButton.type = 'button';
    applyButton.className = 'decimal-hint-apply';
    applyButton.textContent = `${typedPlaces}자리로 바꾸기`;
    applyButton.addEventListener('click', () => {
        hideDecimalHint();
        setDecimalCustom(measurementInput, typedPlaces, typedText);
        showStatus(`${itemName}: 이 기기에서 소수점 ${typedPlaces}자리로 저장합니다.`, 'success', 2500);
    });
    const closeButton = document.createElement('button');
    closeButton.type = 'button';
    closeButton.className = 'decimal-hint-close';
    closeButton.textContent = '그대로 두기';
    closeButton.addEventListener('click', () => {
        dismissedDecimalHints.add(hintKey);
        hideDecimalHint();
    });
    actions.appendChild(applyButton);
    actions.appendChild(closeButton);

    hint.appendChild(message);
    hint.appendChild(actions);
    document.body.appendChild(hint);
    decimalHintTimer = window.setTimeout(hideDecimalHint, DECIMAL_HINT_DURATION_MS);
}

// 측정값 칸을 벗어날 때: 자리수에 맞추고, 반올림으로 값이 잘렸으면 안내합니다.
function handleMeasurementBlur(measurementInput) {
    const typedText = measurementInput.value.trim();
    const typedPlaces = countTypedDecimalPlaces(typedText);
    const appliedPlaces = effectiveDecimalPlaces(measurementInput);
    applyDecimalFormatting(measurementInput);
    if (appliedPlaces !== null && typedPlaces > appliedPlaces && typedPlaces <= MAX_DECIMAL_PLACES) {
        showDecimalHint(measurementInput, typedText, typedPlaces, appliedPlaces);
    }
}

// 데이터 정렬 함수
function sortFormData(formData, sheetName) {
    const savedOrder = getFromStorage(getOrderStorageKey(sheetName));
    if (!savedOrder || !Array.isArray(savedOrder)) return formData;

    // 저장된 ID 순서대로 정렬
    // uniqueId가 있는 경우를 가정 (없으면 item+location 조합 등을 써야 함)
    // 여기서는 간단히 uniqueId가 있다고 가정합니다.

    const orderMap = {};
    savedOrder.forEach((id, index) => { orderMap[id] = index; });

    return formData.sort((a, b) => {
        const indexA = orderMap[a.uniqueId] !== undefined ? orderMap[a.uniqueId] : 9999;
        const indexB = orderMap[b.uniqueId] !== undefined ? orderMap[b.uniqueId] : 9999;
        return indexA - indexB;
    });
}

//Sortable 제어함수 추가
function initSortable() {
    const el = document.getElementById('measurementForm');
    if (!el) return;

    // 저장 버튼은 드래그 대상에서 제외하기 위해 필터링 필요
    // draggable 옵션으로 .form-group만 드래그 가능하게 설정
    sortableInstance = Sortable.create(el, {
        animation: 150,
        handle: '.drag-handle', // 이 핸들을 잡아야만 드래그 가능
        draggable: '.form-group', // 드래그 가능한 요소
        disabled: true, // 초기엔 비활성화
        ghostClass: 'sortable-ghost',
        onEnd: function (evt) {
            // 드래그가 끝날 때마다 순서 저장
            saveCurrentOrder();

            // 구분선(group-start) 재계산 (순서가 바뀌었으니)
            recalculateDividers();
        }
    });
}

// 정렬 화면은 방문 기록에 한 칸을 둡니다. 그래서 뒤로가기를 누르면 홈이 아니라 정렬 화면만 닫힙니다.
function toggleSortMode() {
    if (isSortMode) {
        // 정렬 버튼으로 끌 때도 그 기록 칸을 지워 둡니다(popstate에서 정렬 화면을 닫음).
        if (window.history.state?.page === 'sort') {
            window.history.back();
            return;
        }
        setSortMode(false);
        return;
    }
    enterSortMode();
}

function enterSortMode() {
    setSortMode(true);
    window.history.pushState({ page: 'sort' }, '', window.location.href);
}

function setSortMode(enabled) {
    const btn = document.getElementById('toggleSortBtn');
    const downloadBtn = document.getElementById('xlsxDownloadBtn'); // 다운로드 버튼 ID
    const resetBtn = document.getElementById('resetOrderBtn');      // 초기화 버튼 ID
    const spacingSelect = document.getElementById('spacingSelect'); // 간격 선택
    const form = document.getElementById('measurementForm');
    if (!btn || !form) return;

    isSortMode = enabled;

    if (isSortMode) {
        // 편집 모드 켜기

        // 1. 버튼 스타일 변경 (파란색 활성화)
        btn.style.background = '#e7f3ff';
        btn.style.borderColor = '#2196f3';
        btn.style.color = '#0b69d3';

        // 2. 버튼 스위칭 (다운로드 숨김, 초기화, 간격 콤보박스 보임)
        if (downloadBtn) downloadBtn.style.display = 'none';
        if (resetBtn) resetBtn.style.display = 'flex';
        if (spacingSelect) spacingSelect.style.display = 'block';

        // 3. Sortable 활성화
        form.classList.add('sort-mode');
        if (sortableInstance) sortableInstance.option('disabled', false);

    } else {
        // 편집 모드 끄기

        // 1. 버튼 스타일 복구
        btn.style.background = '#fff';
        btn.style.borderColor = '#ccc';
        btn.style.color = '#333';

        // 2. 버튼 스위칭 (다운로드 보임, 초기화 숨김, 간격 콤보박스 숨김)
        if (downloadBtn) downloadBtn.style.display = 'flex';
        if (resetBtn) resetBtn.style.display = 'none';
        if (spacingSelect) spacingSelect.style.display = 'none';
        closeSpacingMenu();
        closeDecimalPicker();

        // 3. Sortable 비활성화
        form.classList.remove('sort-mode');
        if (sortableInstance) sortableInstance.option('disabled', true);

        showStatus('순서와 소수점 설정이 이 기기에 저장되었습니다.', 'success', 2000);
    }
}

// 정렬 초기화 핸들러
function handleResetOrder() {
    if (!currentSheetInfo) return;

    if (confirm('순서와 소수점 자리수를 양식 기본값으로 되돌리시겠습니까?')) {
        // 1. 로컬 스토리지에서 순서·소수점 설정 삭제
        const key = getOrderStorageKey(currentSheetInfo.sheetName);
        localStorage.removeItem(key);
        localStorage.removeItem(getDecimalStorageKey(currentSheetInfo.sheetName));

        // 2. 알림 표시
        showStatus('순서와 소수점 설정이 초기화되었습니다.', 'success', 1000);

        // 3. 폼 새로고침 (기본 순서로 다시 렌더링). 정렬 화면에서 누른 것이므로 정렬 화면을 이어갑니다.
        resumeSortModeAfterRender = isSortMode;
        loadSelectedForm();
    }
}

// 간격 변경 핸들러
function handleSpacingChange(pxValue) {
    // 1. CSS 변수 값을 변경하여 즉시 반영
    document.documentElement.style.setProperty('--input-margin', pxValue + 'px');

    // 2. 사용자가 선택한 값을 로컬스토리지에 저장 (다음에 왔을 때도 유지)
    localStorage.setItem('userFormSpacing', pxValue);

    // 3. 간격 선택 버튼·목록 표시 맞추기
    updateSpacingDropdown(pxValue);
}

// --- 간격 선택 (PC 드롭다운처럼 버튼 바로 밑에 목록이 펼쳐짐) ---
const SPACING_OPTIONS = [
    { value: '4', label: '좁게' },
    { value: '8', label: '보통' },
    { value: '12', label: '넓게' }
];
const DEFAULT_SPACING = '12';

function spacingLabel(value) {
    return (SPACING_OPTIONS.find((option) => option.value === String(value)) || SPACING_OPTIONS[2]).label;
}

function createSpacingDropdownHtml() {
    const options = SPACING_OPTIONS.map((option) =>
        `<li role="option" class="spacing-option" data-value="${option.value}" aria-selected="false">${option.label}</li>`
    ).join('');
    return `
        <div id="spacingSelect" class="spacing-dropdown" style="display: none;">
            <button type="button" class="spacing-dropdown-button" aria-haspopup="listbox" aria-expanded="false">
                <span class="spacing-dropdown-label">${spacingLabel(DEFAULT_SPACING)}</span>
                <span class="spacing-dropdown-caret" aria-hidden="true">▾</span>
            </button>
            <ul class="spacing-dropdown-menu" role="listbox" aria-label="줄 간격" hidden>${options}</ul>
        </div>
    `;
}

function updateSpacingDropdown(value) {
    const dropdown = document.getElementById('spacingSelect');
    if (!dropdown) return;
    dropdown.dataset.value = String(value);
    const label = dropdown.querySelector('.spacing-dropdown-label');
    if (label) label.textContent = spacingLabel(value);
    dropdown.querySelectorAll('.spacing-option').forEach((option) => {
        option.setAttribute('aria-selected', option.dataset.value === String(value) ? 'true' : 'false');
    });
}

function closeSpacingMenu() {
    const dropdown = document.getElementById('spacingSelect');
    if (!dropdown) return;
    dropdown.querySelector('.spacing-dropdown-menu')?.setAttribute('hidden', '');
    dropdown.querySelector('.spacing-dropdown-button')?.setAttribute('aria-expanded', 'false');
}

function bindSpacingDropdown() {
    const dropdown = document.getElementById('spacingSelect');
    if (!dropdown) return;
    const button = dropdown.querySelector('.spacing-dropdown-button');
    const menu = dropdown.querySelector('.spacing-dropdown-menu');

    button.addEventListener('click', (event) => {
        event.stopPropagation();
        const willOpen = menu.hasAttribute('hidden');
        if (willOpen) menu.removeAttribute('hidden');
        else menu.setAttribute('hidden', '');
        button.setAttribute('aria-expanded', willOpen ? 'true' : 'false');
    });
    menu.addEventListener('click', (event) => {
        const option = event.target.closest('.spacing-option');
        if (!option) return;
        event.stopPropagation();
        handleSpacingChange(option.dataset.value);
        closeSpacingMenu();
    });
    updateSpacingDropdown(localStorage.getItem('userFormSpacing') || DEFAULT_SPACING);
}

// 목록 밖을 누르거나 Esc를 누르면 닫습니다 (한 번만 등록).
document.addEventListener('click', (event) => {
    if (!event.target.closest?.('#spacingSelect')) closeSpacingMenu();
});
document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape') closeSpacingMenu();
});

function saveCurrentOrder() {
    if (!currentSheetInfo) return;

    const formGroups = document.querySelectorAll('#measurementForm .form-group');
    const newOrderIds = Array.from(formGroups).map(el => el.dataset.uniqueId);

    saveToStorage(getOrderStorageKey(currentSheetInfo.sheetName), newOrderIds);
}

function recalculateDividers() {
    // 순서 변경 후, "위치"가 달라지는 지점에 다시 줄을 그어줌
    const formGroups = document.querySelectorAll('#measurementForm .form-group');
    let prevLocPrefix = null;

    formGroups.forEach((group, index) => {
        // 내부 input에서 location 정보 가져오기
        const input = group.querySelector('input');
        const loc = input ? input.dataset.location : '';
        const currLocPrefix = loc.substring(0, 3);

        // 기존 클래스 제거
        group.classList.remove('group-start');

        if (index > 0 && prevLocPrefix !== null && prevLocPrefix !== currLocPrefix) {
            group.classList.add('group-start');
        }
        prevLocPrefix = currLocPrefix;
    });
}
