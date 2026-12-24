// code.js
// [설정] 배포된 웹 앱 URL (CORS 헤더용 - 필요 시 수정)
// const ALLOWED_ORIGIN = "https://somyun.github.io"; // 보안 강화 시 사용
const ALLOWED_ORIGIN = "*";

// [설정] 부산교통공사 로그인 정보는 '프로젝트 설정 > 스크립트 속성'에서 관리합니다.

// [설정] 대상 스프레드시트 ID (기본값)
// 이 ID는 코드 내에서 기본값으로 사용됩니다.
const GLOBAL_TARGET_SPREADSHEET_ID = '19rgzRnTQtOwwW7Ts5NbBuItNey94dAZsEnO7Tk0cm6s';
const FOLDER_ID = '1p0iXXAWa6iwmj2nUuHm_PntlaV9CgQ7w'; // 업로드할 폴더
const TARGET_SPREADSHEET_ID = '19rgzRnTQtOwwW7Ts5NbBuItNey94dAZsEnO7Tk0cm6s'; // ERP점검웹앱 파일 ID
const FORM_LIST_SHEET_NAME = 'FormList'; // 양식 목록을 저장할 시트 이름
const FIREBASE_FORM_PUBLISH_URL = 'https://asia-northeast3-btcwebapp-551bd.cloudfunctions.net/enqueueFormPublish';

// [설정] 측정값 소수점 자리수
// 양식 시트의 J열(10번째 열)에 항목별 소수점 자리수를 둡니다. 원본 양식에는 없는 열이라
// 업로드할 때 항목의 측정위치·내역·단위로 정한 값(DECIMAL_PLACE_RULES)을 기본값으로 채워 넣습니다.
const DECIMAL_PLACES_COLUMN = 10; // J열
const DECIMAL_PLACES_HEADER = '소수점';

/**
 * GET 요청을 처리합니다 (데이터 조회용)
 */
function doGet(e) {
    console.log("doGet 함수 시작. 매개변수:", JSON.stringify(e.parameter));

    const action = e.parameter.action;

    // 1. 단순 웹 앱 접속 (HTML 반환, 실제 프론트는 깃허브)
    if (!action && !e.parameter.fileId) {
        return ContentService.createTextOutput("이 웹 앱은 API 서버로 동작합니다. 깃허브 프론트엔드를 이용해주세요.");
    }

    // 2. XLSX 다운로드
    if (e.parameter.fileId && e.parameter.sheetName) {
        return handleXlsxDownload(e);
    }

    // 3. API 요청 처리
    try {
        let result;
        switch (action) {
            case 'getFormList':
                result = getFormList(); // 기존 getFormList (웹앱용) 재사용
                break;

            case 'getFormDataForWeb':
                assertPublicFormSheet_(e.parameter.sheetName);
                result = getFormDataForWeb(e.parameter.sheetName);
                break;

            case 'getFormSnapshot':
                assertPublicFormSheet_(e.parameter.sheetName);
                result = getFormSnapshot(e.parameter.sheetName);
                break;

            case 'getValidationDataFromDB':
                // JSON 문자열로 넘어온 uniqueIds 파싱
                const uniqueIds = JSON.parse(e.parameter.uniqueIds || '[]');
                result = getValidationDataFromDB(uniqueIds);
                break;

            case 'getBoardData':
                result = handleGetBoardData();
                break;

            case 'getUserSettings':
                result = getUserSettings(e.parameter.token);
                break;

            case 'getPushLogs':
                result = getPushLogs(e.parameter.token);
                break;

            // 오토핫키용 레거시 지원 (필요하다면 유지)
            case 'getMeasurements':
                assertPublicFormSheet_(e.parameter.sheetName);
                const data = getMeasurementData(e.parameter.sheetName);
                // Blob 리턴은 JSON 래핑 불가하므로 직접 리턴 (CORS 문제 가능성 있음, 깃허브에선 안씀)
                return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);

            default:
                result = { error: `알 수 없는 action: ${action} ` };
        }

        return createCorsResponse(result);

    } catch (err) {
        return createCorsResponse({ error: err.message, stack: err.stack });
    }
}

/**
 * POST 요청을 처리합니다 (데이터 변경/업로드용)
 */
function doPost(e) {
    console.log("doPost 함수 시작.");

    try {
        // POST 데이터 파싱 (JSON 바디)
        const requestData = JSON.parse(e.postData.contents);
        const action = requestData.action;
        let result;

        switch (action) {
            case 'uploadFileBase64':
                result = uploadFileBase64(requestData.fileData, requestData.userChoice);
                break;

            case 'saveMeasurementsToSheet':
                // 측정값 저장은 Firebase(submitMeasurements)만 합니다. 시트에 바로 쓰면
                // Firebase의 오늘 저장값·양식 캐시와 어긋나므로 이 경로는 닫았습니다.
                result = { success: false, error: 'SAVE_MOVED_TO_FIREBASE', message: '측정값 저장은 웹앱 최신 버전에서 해주세요.' };
                break;

            case 'registerToken':
                result = registerToken(
                    requestData.token,
                    requestData.userAgent,
                    requestData.keywords,
                    requestData.isActive
                );
                break;

            case 'requestMapAuthCode':
                result = requestMapAuthCode(requestData.email);
                break;

            case 'stageUpload':
                result = stageUpload(requestData.fileData);
                break;

            case 'finalizeUpload':
                result = finalizeUpload(requestData.uploadToken, requestData.formName, requestData.userChoice);
                break;

            case 'cancelUpload':
                result = cancelUpload(requestData.uploadToken);
                break;

            case 'verifyAdmin':
                result = verifyAdmin(requestData.password);
                break;

            case 'renameForm':
                result = renameForm(requestData.password, requestData.oldName, requestData.newName);
                break;

            case 'verifyMapAuthCode':
                result = verifyMapAuthCode(requestData.email, requestData.code);
                break;

            default:
                result = { error: `알 수 없는 POST action: ${action} ` };
        }

        return createCorsResponse(result);

    } catch (err) {
        return createCorsResponse({ error: err.message, stack: err.stack });
    }
}

/**
 * CORS 헤더를 포함한 JSON 응답을 생성하는 헬퍼 함수
 */
function createCorsResponse(data) {
    return ContentService.createTextOutput(JSON.stringify(data))
        .setMimeType(ContentService.MimeType.JSON);
    // .setHeader('Access-Control-Allow-Origin', '*'); // Apps Script `ContentService`에는 setHeader 없음
    // Apps Script 웹앱은 기본적으로 리다이렉트를 통해 CORS를 어느정도 허용하지만,
    // fetch 모드시 redirect: 'follow'가 필요함.
}

/**
 * Firestore에는 작업만 등록하고 실제 GAS 조회/캐시 발행은 Firebase 트리거가 처리합니다.
 * BWA_PUBLISHER_TOKEN은 Apps Script의 스크립트 속성에 배포 시 설정해야 합니다.
 */
function enqueueFirebaseFormPublish(sheetName, revision, source, renamedFrom) {
    const token = PropertiesService.getScriptProperties().getProperty('BWA_PUBLISHER_TOKEN');
    if (!token) {
        console.error('BWA_PUBLISHER_TOKEN 스크립트 속성이 설정되지 않았습니다.');
        return { queued: false, error: 'FIREBASE_PUBLISH_TOKEN_NOT_CONFIGURED' };
    }
    const payload = {
        sheetName: sheetName,
        revision: revision,
        source: source || 'gas',
        eventId: Utilities.getUuid()
    };
    // 이름 변경이면 옛 이름을 함께 보내, Firebase가 옛 이름의 캐시·엑셀·임시저장값을 새 이름으로 옮기거나 지우게 합니다.
    if (renamedFrom) payload.renamedFrom = renamedFrom;
    let lastError = null;
    for (let attempt = 1; attempt <= 3; attempt++) {
        try {
            const response = UrlFetchApp.fetch(FIREBASE_FORM_PUBLISH_URL, {
                method: 'post',
                contentType: 'application/json',
                headers: { 'x-bwa-publisher-token': token },
                payload: JSON.stringify(payload),
                muteHttpExceptions: true
            });
            const status = response.getResponseCode();
            const body = JSON.parse(response.getContentText() || '{}');
            if (status >= 200 && status < 300 && body.ok === true) {
                return { queued: true, jobId: body.result.jobId, created: body.result.created };
            }
            lastError = new Error(`FIREBASE_PUBLISH_HTTP_${status}`);
        } catch (error) {
            lastError = error;
        }
        if (attempt < 3) Utilities.sleep(attempt * 250);
    }
    const errorCode = String(lastError && lastError.message || 'FIREBASE_PUBLISH_ENQUEUE_FAILED');
    console.error(`Firebase 양식 발행 작업 등록 실패: ${errorCode}`);
    return { queued: false, error: errorCode };
}

// -----------------------------------------------------------------------
// 아래부터는 기존 비즈니스 로직 함수들 (기존 code.js 내용 그대로 유지 + 일부 수정)
// -----------------------------------------------------------------------

// 양식이 아닌 내부 탭. FormList에 같은 이름이 등록되더라도 공개 API로는 내보내지 않습니다.
const PRIVATE_SHEET_NAMES = [FORM_LIST_SHEET_NAME, 'FCM_Logs', 'FCM_Tokens', 'DB', '피벗'];

// 공개 API(doGet)로 읽을 수 있는 탭인지 확인합니다. FormList에 등록된 양식만 통과합니다.
// 목록을 매번 읽으므로 새로 올리거나 이름을 바꾼 양식도 바로 허용됩니다.
function assertPublicFormSheet_(sheetName) {
    const name = String(sheetName || '').normalize('NFC');
    // 시트 이름은 대소문자를 구분하지 않고 찾아지므로 내부 탭도 대소문자 없이 비교합니다.
    const isPrivate = PRIVATE_SHEET_NAMES.some((item) => item.toLowerCase() === name.toLowerCase());
    if (!name || isPrivate) throw new Error('SHEET_NOT_ALLOWED');
    const rows = formListRows_(SpreadsheetApp.openById(TARGET_SPREADSHEET_ID)).rows;
    if (!rows.some((row) => row.name.normalize('NFC') === name)) throw new Error('SHEET_NOT_ALLOWED');
}

function handleXlsxDownload(e) {
    // XLSX 다운로드 처리는 GET으로 URL을 열어서 처리하므로 JSON 반환이 아님.
    // 기존 로직 복사 (생략 없이 구현 필요 시 복사)
    // 여기서는 기존 code.js의 37~100라인 내용을 함수화했다고 가정

    // (기존 코드의 해당 부분 로직)
    const fileId = e.parameter.fileId;
    const filename = decodeURIComponent(e.parameter.filename || 'downloaded_file.xlsx');
    const sheetName = decodeURIComponent(e.parameter.sheetName);
    const expectedRevision = e.parameter.expectedRevision
        ? decodeURIComponent(e.parameter.expectedRevision)
        : '';
    let tempSpreadsheetId = null;

    try {
        // 이 API는 로그인 없이 열려 있고 소유자 권한으로 실행되므로, 운영 시트의 양식만 내보냅니다.
        if (fileId !== TARGET_SPREADSHEET_ID) throw new Error('FILE_NOT_ALLOWED');
        assertPublicFormSheet_(sheetName);
        const originalSpreadsheet = SpreadsheetApp.openById(fileId);
        const sourceRevision = expectedRevision
            ? assertXlsxSourceRevision(originalSpreadsheet, sheetName, expectedRevision)
            : null;
        const sourceSheet = originalSpreadsheet.getSheetByName(sheetName);
        if (!sourceSheet) throw new Error(`시트 '${sheetName}'을(를) 찾을 수 없습니다.`);

        const tempSpreadsheet = SpreadsheetApp.create('ExportTemp_' + new Date().getTime());
        tempSpreadsheetId = tempSpreadsheet.getId();

        const copiedSheet = sourceSheet.copyTo(tempSpreadsheet);
        copiedSheet.setName(sheetName);
        tempSpreadsheet.setActiveSheet(copiedSheet);
        tempSpreadsheet.moveActiveSheet(1);

        const defaultSheet = tempSpreadsheet.getSheetByName('Sheet1');
        if (defaultSheet) {
            tempSpreadsheet.deleteSheet(defaultSheet);
        }

        SpreadsheetApp.flush();

        const exportUrl = `https://docs.google.com/spreadsheets/d/${tempSpreadsheetId}/export?format=xlsx`;
        const response = UrlFetchApp.fetch(exportUrl, {
            headers: {
                Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
            },
            muteHttpExceptions: true
        });

        if (response.getResponseCode() !== 200) {
            throw new Error(`엑셀 다운로드 실패: 상태코드 ${response.getResponseCode()}`);
        }

        const blob = response.getBlob().setName(filename);
        const base64Data = Utilities.base64Encode(blob.getBytes());

        const jsonOutput = {
            filename: filename,
            base64: base64Data,
            sourceRevision: sourceRevision
        };

        return createCorsResponse(jsonOutput);

    } catch (error) {
        console.error('엑셀 다운로드 처리 중 오류:', error);
        return createCorsResponse({ error: error.message });
    } finally {
        if (tempSpreadsheetId) {
            try {
                DriveApp.getFileById(tempSpreadsheetId).setTrashed(true);
            } catch (e) { }
        }
    }
}

// 날짜는 FormList C열 날짜 셀을 거치며 밀리초가 조금 어긋날 수 있어 1초 안쪽은 같은 날짜로 봅니다.
// (Firebase functions/lib/revisions.js 의 REVISION_TOLERANCE_MS 와 같은 값)
const REVISION_TOLERANCE_MS = 1000;

// FormList에서 그 양식의 수정일(밀리초)을 읽습니다.
function readFormListRevisionTime(spreadsheet, sheetName) {
    const formListSheet = spreadsheet.getSheetByName(FORM_LIST_SHEET_NAME);
    if (!formListSheet || formListSheet.getLastRow() < 2) {
        throw new Error('FORM_LIST_ENTRY_NOT_FOUND');
    }
    const rows = formListSheet.getRange(2, 1, formListSheet.getLastRow() - 1, 3).getValues();
    const normalizedSheetName = String(sheetName).normalize('NFC');
    const match = rows.find(row => String(row[0]).normalize('NFC') === normalizedSheetName);
    if (!match) throw new Error('FORM_LIST_ENTRY_NOT_FOUND');
    const actualTime = match[2] instanceof Date
        ? match[2].getTime()
        : new Date(match[2]).getTime();
    if (!Number.isFinite(actualTime)) throw new Error('INVALID_FORM_LIST_REVISION');
    return actualTime;
}

// 기다리는 저장이 시트에 이미 반영됐는지 확인합니다. 그 뒤에 또 저장됐어도(더 새것) 통과입니다.
// 아직 반영 전이면 SOURCE_REVISION_BEHIND (Firebase가 잠시 뒤 다시 시도). 실제 시트 날짜를 돌려줍니다.
function assertXlsxSourceRevision(spreadsheet, sheetName, expectedRevision) {
    const expectedTime = new Date(expectedRevision).getTime();
    if (!Number.isFinite(expectedTime)) throw new Error('INVALID_EXPECTED_REVISION');
    const actualTime = readFormListRevisionTime(spreadsheet, sheetName);
    if (actualTime < expectedTime - REVISION_TOLERANCE_MS) throw new Error('SOURCE_REVISION_BEHIND');
    return new Date(actualTime).toISOString();
}

// 양식 한 개의 수정일과 행을 한 번에 돌려줍니다. 행을 읽는 사이 저장이 끼어들면(수정일이 바뀜)
// 다시 읽어서, 수정일과 행 내용이 서로 맞는 묶음만 내보냅니다. Firebase 게시기가 이것을 씁니다.
function getFormSnapshot(sheetName) {
    if (!sheetName) throw new Error('INVALID_SHEET_NAME');
    const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    for (let attempt = 1; attempt <= 3; attempt++) {
        const before = readFormListRevisionTime(spreadsheet, sheetName);
        const rows = getFormDataForWeb(sheetName);
        const after = readFormListRevisionTime(spreadsheet, sheetName);
        if (before === after) {
            return {
                sheetName: sheetName,
                lastModifiedDate: new Date(after).toISOString(),
                rows: rows
            };
        }
        Utilities.sleep(attempt * 300);
    }
    throw new Error('FORM_SNAPSHOT_UNSTABLE');
}

// ... (나머지 기존 함수들: initializeFormListSheet, uploadFileBase64, recordUploadedForm, getFormList, etc.)
// ... (기존 code.js의 나머지 함수들을 모두 여기에 포함시켜야 함. 사용자에게는 기존 함수들을 복사하라고 안내)

function initializeFormListSheet() {
    const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    let formListSheet = spreadsheet.getSheetByName(FORM_LIST_SHEET_NAME);

    if (!formListSheet) {
        formListSheet = spreadsheet.insertSheet(FORM_LIST_SHEET_NAME);
        formListSheet.appendRow(['Sheet Name', 'Spreadsheet ID', 'Last Modified']);
    }
}

function uploadFileBase64(fileData, userChoice) {
    // ... (기존 uploadFileBase64 코드 복사)
    console.log(`uploadFileBase64 함수 시작. 사용자 선택: ${userChoice}`);
    try {
        if (!fileData || !fileData.name || !fileData.mimeType || !fileData.data) {
            throw new Error("파일 데이터가 불완전합니다. 이름, MIME 타입, 데이터가 모두 필요합니다.");
        }

        const standardXlsxMimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
        const blob = Utilities.newBlob(Utilities.base64Decode(fileData.data), standardXlsxMimeType, fileData.name);
        const convertedFileMetadata = {
            name: fileData.name.replace(/\.[^/.]+$/, "") + '_temp_upload_' + new Date().getTime(),
            mimeType: MimeType.GOOGLE_SHEETS,
            parents: [FOLDER_ID],
            convert: true
        };
        const convertedDriveFile = Drive.Files.create(convertedFileMetadata, blob);
        const tempFileId = convertedDriveFile.id;

        const sourceSpreadsheet = SpreadsheetApp.openById(tempFileId);
        const sourceSheet = sourceSpreadsheet.getSheets()[0];
        const targetSpreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const newSheetName = fileData.name.replace(/\.[^/.]+$/, "");

        const existingSheet = targetSpreadsheet.getSheetByName(newSheetName);

        if (existingSheet) {
            if (userChoice === 'overwrite') {
                targetSpreadsheet.deleteSheet(existingSheet);
            } else if (userChoice === 'preserve') {
                DriveApp.getFileById(tempFileId).setTrashed(true);
                return { success: true, preserved: true, message: `기존 '${newSheetName}' 시트가 보존되었습니다.` };
            } else {
                DriveApp.getFileById(tempFileId).setTrashed(true);
                return { success: false, requiresChoice: true, message: `'${newSheetName}' 시트가 이미 존재합니다. 덮어쓰시겠습니까?` };
            }
        }

        const newSheet = sourceSheet.copyTo(targetSpreadsheet);
        newSheet.setName(newSheetName);

        DriveApp.getFileById(tempFileId).setTrashed(true);

        // 소수점 기본값을 J열에 기록 (모든 사용자가 공유하는 양식 기본값)
        try {
            const filledCount = fillDefaultDecimalPlaces(newSheet);
            console.log(`소수점 기본값 ${filledCount}개 기록`);
        } catch (decimalError) {
            console.error('소수점 기본값 기록 실패:', decimalError);
        }

        const revision = recordUploadedForm(newSheetName, TARGET_SPREADSHEET_ID);
        const cachePublish = enqueueFirebaseFormPublish(newSheetName, revision, 'gas-upload');
        const formData = getFormDataForWeb(newSheetName);

        return {
            success: true,
            message: `파일이 성공적으로 업로드 및 변환되었습니다: ${fileData.name}`,
            formData: formData,
            spreadsheetId: TARGET_SPREADSHEET_ID,
            sheetName: newSheetName,
            revision: revision,
            cachePublish: cachePublish
        };

    } catch (error) {
        console.error("파일 업로드 중 오류 발생:", error);
        try { if (tempFileId) DriveApp.getFileById(tempFileId).setTrashed(true); } catch (e) { }
        return { success: false, message: `오류 발생: ${error.message}` };
    }
}

function recordUploadedForm(sheetName, spreadsheetId) {
    // ... (기존과 동일)
    try {
        const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
        const formListSheet = spreadsheet.getSheetByName(FORM_LIST_SHEET_NAME);

        if (!formListSheet) return;

        const data = formListSheet.getDataRange().getValues();
        let foundRowIndex = -1;
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === sheetName) {
                foundRowIndex = i + 1;
                break;
            }
        }

        const now = new Date();
        if (foundRowIndex !== -1) {
            formListSheet.getRange(foundRowIndex, 3).setValue(now);
        } else {
            formListSheet.appendRow([sheetName, spreadsheetId, now]);
        }
        return now.toISOString();
    } catch (error) {
        console.error(error);
        throw error;
    }
}

function getFormList() {
    // ... (기존과 동일)
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const formListSheet = spreadsheet.getSheetByName(FORM_LIST_SHEET_NAME);

        if (!formListSheet || formListSheet.getLastRow() < 2) return [];

        const range = formListSheet.getRange(2, 1, formListSheet.getLastRow() - 1, 3);
        const values = range.getValues();

        if (!Array.isArray(values) || values.length === 0) return [];

        return values.map(row => {
            let lastModifiedDateString = '';
            if (row[2] instanceof Date) {
                lastModifiedDateString = row[2].toISOString();
            } else {
                lastModifiedDateString = String(row[2]);
            }
            return {
                sheetName: row[0],
                spreadsheetId: row[1],
                lastModifiedDate: lastModifiedDateString
            };
        });
    } catch (error) {
        console.error(error);
        return [];
    }
}

// --- 소수점 자리수 추론 ---
// 새 양식은 측정값이 비어 있으므로 값이 아니라 측정위치(D)·측정 지점 내역(E)·단위(G)만 보고 정합니다.
// 위에서부터 처음 맞는 규칙을 씁니다. 맞는 규칙이 없으면 비워 두고(입력한 그대로 저장) J열에서 직접 정합니다.
// 기준: 율리24·호포24·호포154에 직접 넣은 자리수 (2026-12-20). '추정' 표시는 그 세 양식에 없던 항목입니다.
const DECIMAL_PLACE_RULES = [
    { places: 0, name: '번호·카운터', test: r => r.unit === '번호' || r.unit === '회' || /번호|카운터/.test(r.item) },
    { places: 0, name: '탭 위치', test: r => r.unit === 'tap' || /[탭텝]위치/.test(r.itemCompact) },
    { places: 1, name: '충전기 전압·전류', test: r => /충전기|B\/C|밧데리반/.test(r.loc) || r.unit === 'v' },
    { places: 0, name: 'DTR·RTR 온도', test: r => r.isTemperature && /DTR|RTR/.test(r.locItem) },
    { places: 0, name: '주변압기 유온·권선 온도', test: r => r.isTemperature && /MTR|M\.\s*TR|절연유|권선|유온|오일\s*온도/.test(r.locItem) },
    { places: 1, name: 'ATR·소내 온도', test: r => r.isTemperature },
    { places: 2, name: '한전 전력량계', test: r => /한전/.test(r.loc) },
    { places: 0, name: '154kV 전압·전류', test: r => /154/.test(r.loc) && (r.unit === 'kv' || r.unit === 'a') },
    { places: 1, name: '154kV 유효·무효 지침', test: r => /154/.test(r.loc) && /kw|kvar/.test(r.unit) },
    { places: 3, name: '전력량', test: r => /mw|kw/.test(r.unit) || /전력량/.test(r.item) },
    { places: 2, name: 'kV·kA (24kV·7.2kV·컨버터)', test: r => r.unit === 'kv' || r.unit === 'ka' },
    { places: 1, name: '전류 A (24kV·7.2kV)', test: r => r.unit === 'a' },
    { places: 1, name: 'OLTC 오일 레벨', test: r => r.unit === 'lev' && /OLTC/.test(r.item) },
    { places: 0, name: '오일 레벨', test: r => r.unit === 'lev' },
    { places: 0, name: '유압(OIL) 압력', test: r => r.unit.indexOf('kgf') === 0 && /OIL/.test(r.item) && !/FILTER/.test(r.item) },
    { places: 1, name: '유압 MPa (추정)', test: r => r.unit === 'mpa' && /유압/.test(r.item) },
    { places: 2, name: 'SF6 압력 MPa (추정)', test: r => r.unit === 'mpa' },
    { places: 1, name: '가스·공기·필터 압력', test: r => r.unit === '바' || r.unit.indexOf('kgf') === 0 }
];

function normalizeDecimalRuleInput(location, item, unit) {
    const loc = String(location || '').toUpperCase().replace(/\s+/g, ' ').trim();
    const itemText = String(item || '').toUpperCase().replace(/\s+/g, ' ').trim();
    const unitText = String(unit || '').toLowerCase().replace(/\s+/g, '');
    return {
        loc: loc,
        item: itemText,
        itemCompact: itemText.replace(/\s+/g, ''),
        locItem: `${loc} ${itemText}`,
        unit: unitText,
        isTemperature: /°c|℃/.test(unitText)
    };
}

// 처음 맞는 규칙 { places, name }. 없으면 null
function matchDecimalPlaceRule(location, item, unit) {
    const input = normalizeDecimalRuleInput(location, item, unit);
    for (let i = 0; i < DECIMAL_PLACE_RULES.length; i++) {
        if (DECIMAL_PLACE_RULES[i].test(input)) return DECIMAL_PLACE_RULES[i];
    }
    return null;
}

function inferDecimalPlaces(location, item, unit) {
    const rule = matchDecimalPlaceRule(location, item, unit);
    return rule ? rule.places : null;
}

// 시트에 적힌 자리수("2", "2.0")를 정수로. 비어 있거나 이상하면 null
function parseDecimalPlaces(value) {
    const text = String(value === null || value === undefined ? '' : value).trim();
    if (!/^\d+(?:\.0*)?$/.test(text)) return null;
    const places = parseInt(text, 10);
    return places >= 0 && places <= 10 ? places : null;
}

// DB 시트를 한 번에 읽어 측정지점 ID -> 행 맵으로 만듭니다.
function loadDbLookup(spreadsheet) {
    const dbSheet = spreadsheet.getSheetByName("DB");
    const dbDataMap = new Map();
    let dbHeaderDates = [];

    if (dbSheet && dbSheet.getLastRow() >= 2) {
        const dbLastRow = dbSheet.getLastRow();
        const dbLastCol = dbSheet.getLastColumn();

        const dbValues = dbSheet.getRange(2, 1, dbLastRow - 1, dbLastCol).getDisplayValues();

        // Fetch header for dates (Row 1) if needed for 'RecentDate' formatting
        if (dbLastCol > 0) {
            dbHeaderDates = dbSheet.getRange(1, 1, 1, dbLastCol).getValues()[0];
        }

        dbValues.forEach(row => {
            const uId = row[0]; // Unique ID (Column A)
            if (uId) {
                dbDataMap.set(uId, row);
            }
        });
    }
    return { dbDataMap: dbDataMap, dbHeaderDates: dbHeaderDates };
}

// 업로드한 양식의 J열 '소수점'이 비어 있는 행을 규칙으로 정한 값으로 채웁니다.
// 이미 적혀 있는 값은 그대로 두고, J열을 다른 용도로 쓰는 양식이면 건드리지 않습니다.
function fillDefaultDecimalPlaces(sheet) {
    const startRow = 2;
    const lastRow = sheet.getLastRow();
    if (lastRow < startRow) return 0;

    const headerCell = sheet.getRange(1, DECIMAL_PLACES_COLUMN);
    const header = String(headerCell.getDisplayValue() || '').trim();
    if (header && header !== DECIMAL_PLACES_HEADER) {
        console.warn(`J열 머리글이 '${header}'라서 소수점 기본값을 쓰지 않았습니다.`);
        return 0;
    }

    const rowCount = lastRow - startRow + 1;
    // C열(측정지점) ~ J열(소수점)
    const rows = sheet.getRange(startRow, 3, rowCount, DECIMAL_PLACES_COLUMN - 2).getDisplayValues();
    let filled = 0;
    const decimalColumn = rows.map(row => {
        const existing = row[7];
        if (String(existing || '').trim() !== '') return [existing];
        if (!row[1]) return [''];
        // row: C 측정지점, D 측정위치, E 측정 지점 내역, F 측정값, G 단위
        const inferred = inferDecimalPlaces(row[1], row[2], row[4]);
        if (inferred === null) return [''];
        filled++;
        return [inferred];
    });

    if (!header) headerCell.setValue(DECIMAL_PLACES_HEADER);
    sheet.getRange(startRow, DECIMAL_PLACES_COLUMN, rowCount, 1).setValues(decimalColumn);
    return filled;
}

function getFormDataForWeb(sheetName) {
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const sheet = spreadsheet.getSheetByName(sheetName);

        if (!sheet) return [];

        const startRow = 2;
        const lastRow = sheet.getLastRow();
        if (lastRow < startRow) return [];

        // C열(측정지점) ~ J열(소수점)
        const dataRange = sheet.getRange(startRow, 3, lastRow - startRow + 1, DECIMAL_PLACES_COLUMN - 2);
        const values = dataRange.getDisplayValues();

        // 1. Prepare DB Data for lookup (Batch read)
        const dbLookup = loadDbLookup(spreadsheet);
        const dbDataMap = dbLookup.dbDataMap;
        const dbHeaderDates = dbLookup.dbHeaderDates;

        const formData = [];
        values.forEach(row => {
            if (row[1]) {
                const itemObj = {
                    uniqueId: row[0],
                    location: row[1],
                    item: row[2],
                    value: row[3],
                    unit: row[4],
                    validation: null,
                    recentInfo: null,
                    decimalPlaces: null,
                    decimalSource: null
                };

                // 소수점 자리수: 양식 J열 값이 있으면 그 값, 없으면 측정위치·내역·단위 규칙으로 추론
                const sheetDecimalPlaces = parseDecimalPlaces(row[7]);
                if (sheetDecimalPlaces !== null) {
                    itemObj.decimalPlaces = sheetDecimalPlaces;
                    itemObj.decimalSource = 'form';
                } else {
                    // J열이 없는 예전 양식은 불러올 때마다 규칙으로 정합니다.
                    const inferred = inferDecimalPlaces(itemObj.location, itemObj.item, itemObj.unit);
                    if (inferred !== null) {
                        itemObj.decimalPlaces = inferred;
                        itemObj.decimalSource = 'auto';
                    }
                }

                // 2. Lookup Validation Data
                if (itemObj.uniqueId && dbDataMap.has(itemObj.uniqueId)) {
                    const dbRow = dbDataMap.get(itemObj.uniqueId);

                    // Min/Max values (Index 5: F, Index 4: E based on previous logic observation)
                    // Note: User suspected column mismatch but asked to just optimize flow first.
                    // Keeping existing column index logic: E(4)=Max, F(5)=Min from previous getValidationDataFromDB
                    const maxValue = dbRow[4];
                    const minValue = dbRow[5];

                    let recentValue = null;
                    let recentDate = null;

                    // Recent value logic: Find first non-empty cell starting from Index 11 (L Column)
                    for (let j = 11; j < dbRow.length; j++) {
                        if (dbRow[j] && dbRow[j].toString().trim() !== '') {
                            recentValue = dbRow[j];
                            // Format date from header
                            if (dbHeaderDates && dbHeaderDates[j]) {
                                try {
                                    // Use Utilities.formatDate for server-side formatting
                                    recentDate = Utilities.formatDate(new Date(dbHeaderDates[j]), Session.getScriptTimeZone(), "M월d일");
                                } catch (e) { recentDate = ""; }
                            }
                            break;
                        }
                    }

                    itemObj.validation = {
                        minValue: minValue,
                        maxValue: maxValue
                    };
                    itemObj.recentInfo = {
                        value: recentValue,
                        date: recentDate
                    };
                }

                formData.push(itemObj);
            }
        });
        return formData;
    } catch (error) {
        console.error(error);
        return [];
    }
}

function getValidationDataFromDB(uniqueIds) {
    // ... (기존과 동일)
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const dbSheet = spreadsheet.getSheetByName("DB");
        if (!dbSheet) return {};
        const dbLastRow = dbSheet.getLastRow();
        if (dbLastRow < 2) return {};

        const lastColumn = dbSheet.getLastColumn();
        const dbRange = dbSheet.getRange(2, 1, dbLastRow - 1, lastColumn);
        const dbValues = dbRange.getDisplayValues();

        const validationData = {};

        uniqueIds.forEach(uniqueId => {
            if (!uniqueId) return;

            for (let i = 0; i < dbValues.length; i++) {
                const dbUniqueId = dbValues[i][0];

                if (dbUniqueId === uniqueId) {
                    const minValue = dbValues[i][5];
                    const maxValue = dbValues[i][4];

                    let recentValue = null;
                    let recentDate = null;
                    for (let j = 11; j < dbValues[i].length; j++) {
                        if (dbValues[i][j] && dbValues[i][j].toString().trim() !== '') {
                            recentValue = dbValues[i][j];
                            recentDate = Utilities.formatDate(dbSheet.getRange(1, j + 1).getValue(), Session.getScriptTimeZone(), "M월d일");
                            break;
                        }
                    }

                    validationData[uniqueId] = {
                        minValue: minValue,
                        maxValue: maxValue,
                        recentValue: recentValue,
                        recentDate: recentDate
                    };
                    break;
                }
            }
        });
        return validationData;

    } catch (error) {
        console.error(error);
        return {};
    }
}

// --- FCM Token Management ---
function registerToken(token, userAgent, keywords = "", isActive = true) {
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const sheetName = 'FCM_Tokens';
        let sheet = spreadsheet.getSheetByName(sheetName);

        if (!sheet) {
            sheet = spreadsheet.insertSheet(sheetName);
            sheet.appendRow(['Token', 'UserAgent', 'LastUpdated', 'Keywords', 'IsActive']);
        } else {
            // 헤더 확인 및 보강
            const headers = sheet.getRange(1, 1, 1, 5).getValues()[0];
            if (headers.length < 5 || headers[4] === "") {
                sheet.getRange(1, 4).setValue('Keywords');
                sheet.getRange(1, 5).setValue('IsActive');
            }
        }

        const data = sheet.getDataRange().getValues();
        let foundRow = -1;

        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === token) {
                foundRow = i + 1;
                break;
            }
        }

        const now = new Date();
        if (foundRow > 0) {
            sheet.getRange(foundRow, 2).setValue(userAgent);
            sheet.getRange(foundRow, 3).setValue(now);
            sheet.getRange(foundRow, 4).setValue(keywords);
            sheet.getRange(foundRow, 5).setValue(isActive);
        } else {
            sheet.appendRow([token, userAgent, now, keywords, isActive]);
        }

        return { success: true, message: 'Settings saved successfully' };
    } catch (e) {
        console.error('Registration failed', e);
        return { success: false, message: e.message };
    }
}

function getUserSettings(token) {
    if (!token) return { success: false, message: 'Token missing' };
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const sheet = spreadsheet.getSheetByName('FCM_Tokens');
        if (!sheet) return { success: true, keywords: "", isActive: false };

        const data = sheet.getDataRange().getValues();
        for (let i = 1; i < data.length; i++) {
            if (data[i][0] === token) {
                const isActiveRaw = data[i][4];
                let isActive = false;
                if (isActiveRaw === true) {
                    isActive = true;
                } else if (typeof isActiveRaw === 'string') {
                    isActive = isActiveRaw.trim().toLowerCase() === 'true';
                }

                return {
                    success: true,
                    keywords: data[i][3] || "",
                    isActive: isActive
                };
            }
        }
        return { success: true, keywords: "", isActive: false };
    } catch (e) {
        return { success: false, message: e.message };
    }
}

/**
 * 키워드 매칭 로직 (쉼표: OR, 공백: AND)
 * 예: "전기사업소, 경전철 전기"
 * => ("전기사업소" 포함) OR ("경전철" AND "전기" 포함)
 */
function checkKeywordMatch(postTitle, keywordString) {
    if (!keywordString || keywordString.trim() === "") return true; // 키워드 없으면 전체 알림

    const orGroups = keywordString.split(',').map(s => s.trim()).filter(s => s !== "");

    return orGroups.some(group => {
        const andTerms = group.split(/\s+/).filter(s => s !== "");
        return andTerms.every(term => postTitle.toLowerCase().includes(term.toLowerCase()));
    });
}

// --- Real Data Notification Dispatch ---
// --- Real Data Notification Dispatch ---
function checkNewPosts() {
    console.log("새 게시글 확인 시작...");
    const scriptProperties = PropertiesService.getScriptProperties();
    let lastPostId = parseInt(scriptProperties.getProperty('LAST_POST_ID') || '0', 10);

    const boardData = fetchBoardList(loginToHumetro()); // hugether.js 함수 호출

    if (!boardData || boardData.length === 0) {
        console.log("게시글을 가져오지 못했습니다.");
        return;
    }

    // 새 글 필터링 (저장된 ID보다 큰 ID)
    const newPosts = boardData.filter(post => post.id > lastPostId);

    if (newPosts.length === 0) {
        console.log("새로운 게시글이 없습니다.");
        return;
    }

    // ID 오름차순 정렬 (옛날 글 -> 최신 글 순으로 알림 발송)
    newPosts.sort((a, b) => a.id - b.id);

    console.log(`새 글 발견: ${newPosts.length}개`);

    // 알림 발송
    sendNotificationsForNewPosts(newPosts);

    // 마지막 ID 갱신 (가장 큰 ID)
    const maxId = newPosts[newPosts.length - 1].id;
    scriptProperties.setProperty('LAST_POST_ID', maxId.toString());
    console.log(`LAST_POST_ID 갱신: ${maxId}`);
}

function sendNotificationsForNewPosts(posts) {
    if (!posts || posts.length === 0) return;

    const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    const sheet = spreadsheet.getSheetByName('FCM_Tokens');
    if (!sheet) return;

    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return;

    posts.forEach(post => {
        const postTitle = post.title;
        const postLink = post.link;

        for (let i = 1; i < data.length; i++) {
            const token = data[i][0];
            const keywords = data[i][3] || "";
            const isActive = data[i][4];

            // 알람 꺼둔 사용자 제외
            if (isActive === false || isActive === "FALSE" || isActive === "false") continue;

            if (checkKeywordMatch(postTitle, keywords)) {
                console.log(`알림 매칭 성공: [${postTitle}] -> ${token.substring(0, 10)}...`);

                const sendResult = sendFCMNotification(
                    token,
                    "해피휴게더",
                    postTitle, // 본문에 게시글 제목 넣기
                    "https://www.humetro.busan.kr/homepage/default/img/common/logo.png", // 아이콘
                    postLink // 클릭 시 이동 링크
                );

                logFCMNotification(token, postTitle, postLink, keywords, sendResult.success, sendResult.message);
            }
        }
    });
}

/**
 * 10분마다 실행될 트리거 설정 (한 번만 실행 필요)
 */
function setupTrigger() {
    // 기존 트리거 삭제 (중복 방지)
    const triggers = ScriptApp.getProjectTriggers();
    for (const trigger of triggers) {
        if (trigger.getHandlerFunction() === 'checkNewPosts') {
            ScriptApp.deleteTrigger(trigger);
        }
    }

    // 새 트리거 생성 (10분 간격)
    ScriptApp.newTrigger('checkNewPosts')
        .timeBased()
        .everyMinutes(10)
        .create();

    console.log("checkNewPosts 트리거가 설정되었습니다 (10분 간격).");
}

// 테스트용 함수 업데이트
function testHugetherPush() {
    // 테스트용: 최근 글을 가져와서 강제로 알림 전송 (LAST_POST_ID 무시)
    const boardData = fetchBoardList(loginToHumetro());
    if (boardData && boardData.length > 0) {
        console.log("[테스트] 가장 최근 글 1개로 알림 전송 테스트");
        sendNotificationsForNewPosts([boardData[0]]);
    }
}

// --- 푸시 알림 로그 관리 ---
function logFCMNotification(token, title, link, keywords, success, errorMessage) {
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const sheetName = 'FCM_Logs';
        let sheet = spreadsheet.getSheetByName(sheetName);

        if (!sheet) {
            sheet = spreadsheet.insertSheet(sheetName);
            sheet.appendRow(['Timestamp', 'Token', 'Title', 'Link', 'MatchedKeywords', 'Success', 'ErrorMessage']);
            // 첫번째 행 강조 및 고정
            sheet.getRange(1, 1, 1, 7).setBackground('#e0e0e0').setFontWeight('bold');
            sheet.setFrozenRows(1);
        }

        const now = new Date();
        sheet.appendRow([now, token, title, link, keywords, success ? "성공" : "실패", errorMessage || ""]);

    } catch (e) {
        console.error('로그 저장 실패', e);
    }
}

function getPushLogs(token) {
    if (!token) return { success: false, message: 'Token missing' };
    try {
        const spreadsheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const sheet = spreadsheet.getSheetByName('FCM_Logs');
        if (!sheet) return { success: true, logs: [] };

        const data = sheet.getDataRange().getValues();
        if (data.length < 2) return { success: true, logs: [] };

        const logs = [];
        // 역순 탐색 (최근 기록부터 상위 50개)
        for (let i = data.length - 1; i >= 1; i--) {
            const rowToken = data[i][1];
            if (rowToken === token) {
                let timestampStr = "";
                if (data[i][0] instanceof Date) {
                    timestampStr = Utilities.formatDate(data[i][0], Session.getScriptTimeZone(), "MM/dd HH:mm:ss");
                } else {
                    timestampStr = String(data[i][0]);
                }

                logs.push({
                    timestamp: timestampStr,
                    title: data[i][2],
                    link: data[i][3],
                    keywords: data[i][4],
                    status: data[i][5],
                    error: data[i][6]
                });

                if (logs.length >= 50) break; // 최대 50개까지만 호출
            }
        }
        return { success: true, logs: logs };
    } catch (e) {
        return { success: false, message: e.message };
    }
}

// =======================================================================
// 양식 업로드 2단계(임시 업로드 → 이름 확정)와 관리자 양식 이름 변경
// - 임시 업로드는 '_upload_<시각>_<난수>' 숨김 시트로만 만들고 FormList·Firebase에는 올리지 않습니다.
// - 이름을 정하면(finalizeUpload) 시트 이름을 바꾸고 FormList에 기록한 뒤 Firebase 발행을 요청합니다.
// - 양식 이름이 곧 시트 이름이며, 통합자동화 ERP 작업보고의 장소 이름(예: 호포154)과 같아야 연결됩니다.
// =======================================================================
const STAGED_UPLOAD_PREFIX = '_upload_';
const STAGED_UPLOAD_MAX_AGE_MS = 24 * 60 * 60 * 1000;
const FORM_NAME_MAX_LENGTH = 30;

function formListRows_(spreadsheet) {
    const sheet = spreadsheet.getSheetByName(FORM_LIST_SHEET_NAME);
    if (!sheet || sheet.getLastRow() < 2) return { sheet: sheet, rows: [] };
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues();
    return {
        sheet: sheet,
        rows: values.map((row, index) => ({ name: String(row[0]), rowNumber: index + 2 }))
    };
}

// 양식 이름 규칙: 1~30자, 시트 이름에 못 쓰는 문자와 '_'(목록 표시·XLSX 파일명이 '_' 앞만 씀) 금지.
function validateFormName_(value) {
    const name = String(value || '').trim().normalize('NFC');
    if (!name) throw new Error('양식 이름을 입력해주세요.');
    if (name.length > FORM_NAME_MAX_LENGTH) throw new Error(`양식 이름은 ${FORM_NAME_MAX_LENGTH}자 이하로 입력해주세요.`);
    if (/[\[\]\*\?\/\\:'_]/.test(name)) throw new Error("양식 이름에는 [ ] * ? / \\ : ' _ 를 쓸 수 없습니다.");
    if (name === FORM_LIST_SHEET_NAME) throw new Error('쓸 수 없는 이름입니다.');
    return name;
}

function stagedSheetName_(token) {
    if (!/^\d{13}_[a-f0-9]{8}$/.test(String(token || ''))) throw new Error('업로드 정보가 올바르지 않습니다. 다시 업로드해주세요.');
    return STAGED_UPLOAD_PREFIX + token;
}

// 하루 지난 임시 업로드 시트를 지웁니다(이름 확정 없이 창을 닫은 경우).
function cleanupStagedUploads_(spreadsheet) {
    const now = Date.now();
    spreadsheet.getSheets().forEach((sheet) => {
        const match = sheet.getName().match(/^_upload_(\d{13})_[a-f0-9]{8}$/);
        if (match && now - Number(match[1]) > STAGED_UPLOAD_MAX_AGE_MS) {
            try { spreadsheet.deleteSheet(sheet); } catch (e) { console.error('임시 업로드 정리 실패', e); }
        }
    });
}

function countFormRows_(sheet) {
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return 0;
    return sheet.getRange(2, 4, lastRow - 1, 1).getDisplayValues().filter((row) => String(row[0]).trim()).length;
}

/**
 * 1단계: 파일을 변환해 숨김 임시 시트로만 둡니다. 측정 항목이 없으면 바로 지우고 실패로 답합니다.
 */
function stageUpload(fileData) {
    let tempFileId = null;
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
        if (!fileData || !fileData.name || !fileData.data) throw new Error('파일 데이터가 불완전합니다.');
        const xlsxMimeType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
        const blob = Utilities.newBlob(Utilities.base64Decode(fileData.data), xlsxMimeType, fileData.name);
        const converted = Drive.Files.create({
            name: fileData.name.replace(/\.[^/.]+$/, '') + '_temp_upload_' + Date.now(),
            mimeType: MimeType.GOOGLE_SHEETS,
            parents: [FOLDER_ID]
        }, blob);
        tempFileId = converted.id;

        const sourceSheet = SpreadsheetApp.openById(tempFileId).getSheets()[0];
        const target = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        cleanupStagedUploads_(target);

        const token = Date.now() + '_' + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
        const staged = sourceSheet.copyTo(target);
        staged.setName(stagedSheetName_(token));
        staged.hideSheet();
        DriveApp.getFileById(tempFileId).setTrashed(true);
        tempFileId = null;

        const rowCount = countFormRows_(staged);
        if (!rowCount) {
            target.deleteSheet(staged);
            return { success: false, message: '측정 항목을 찾지 못했습니다. SAP 측정값 양식이 맞는지 확인해주세요.' };
        }
        try { fillDefaultDecimalPlaces(staged); } catch (e) { console.error('소수점 기본값 기록 실패', e); }

        return { success: true, uploadToken: token, rowCount: rowCount, fileName: fileData.name };
    } catch (error) {
        console.error('임시 업로드 실패', error);
        if (tempFileId) { try { DriveApp.getFileById(tempFileId).setTrashed(true); } catch (e) { } }
        return { success: false, message: `업로드 오류: ${error.message}` };
    } finally {
        lock.releaseLock();
    }
}

/**
 * 2단계: 임시 시트에 양식 이름을 붙여 정식 양식으로 등록합니다.
 * 같은 이름의 양식이 있으면 userChoice === 'overwrite'일 때만 기존 양식을 바꿉니다.
 */
function finalizeUpload(uploadToken, formName, userChoice) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
        const name = validateFormName_(formName);
        const target = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const staged = target.getSheetByName(stagedSheetName_(uploadToken));
        if (!staged) return { success: false, expired: true, message: '업로드한 파일을 찾을 수 없습니다. 다시 업로드해주세요.' };

        const existing = target.getSheetByName(name);
        if (existing) {
            const isForm = formListRows_(target).rows.some((row) => row.name === name);
            if (!isForm) return { success: false, message: `'${name}'은(는) 양식이 아닌 시트 이름이라 쓸 수 없습니다.` };
            if (userChoice !== 'overwrite') {
                return { success: false, requiresChoice: true, message: `'${name}' 양식이 이미 있습니다. 새로 올린 파일로 바꾸시겠습니까?` };
            }
            target.deleteSheet(existing);
        }
        staged.setName(name);
        staged.showSheet();

        const revision = recordUploadedForm(name, TARGET_SPREADSHEET_ID);
        const cachePublish = enqueueFirebaseFormPublish(name, revision, 'gas-upload');
        return { success: true, sheetName: name, revision: revision, cachePublish: cachePublish };
    } catch (error) {
        console.error('양식 등록 실패', error);
        return { success: false, message: error.message };
    } finally {
        lock.releaseLock();
    }
}

function cancelUpload(uploadToken) {
    try {
        const target = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const staged = target.getSheetByName(stagedSheetName_(uploadToken));
        if (staged) target.deleteSheet(staged);
        return { success: true };
    } catch (error) {
        return { success: false, message: error.message };
    }
}

// --- 관리자 ---
// 관리자 비밀번호는 Apps Script 프로젝트 설정 > 스크립트 속성 ADMIN_PASSWORD 에 둡니다.
// 틀린 시도는 10분에 5번까지만 받습니다.
function checkAdminPassword_(password) {
    const expected = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
    if (!expected) throw new Error('관리자 비밀번호가 설정되지 않았습니다. Apps Script 스크립트 속성 ADMIN_PASSWORD를 설정해주세요.');
    const cache = CacheService.getScriptCache();
    const failures = Number(cache.get('admin_failures') || 0);
    if (failures >= 5) throw new Error('비밀번호를 여러 번 틀려 10분 동안 잠겼습니다.');
    const given = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password || ''), Utilities.Charset.UTF_8);
    const wanted = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, expected, Utilities.Charset.UTF_8);
    let diff = 0;
    for (let i = 0; i < wanted.length; i++) diff |= given[i] ^ wanted[i];
    if (diff !== 0) {
        cache.put('admin_failures', String(failures + 1), 600);
        throw new Error('관리자 비밀번호가 맞지 않습니다.');
    }
}

function verifyAdmin(password) {
    try {
        checkAdminPassword_(password);
        return { success: true };
    } catch (error) {
        return { success: false, message: error.message };
    }
}

/**
 * 관리자: 양식 이름(=시트 이름)을 바꿉니다. 수정일은 그대로 두어 '오늘 입력한 양식'으로 잘못 보이지 않게 합니다.
 * 이름이 바뀌면 Firebase 양식 키도 바뀌므로, 각 기기의 즐겨찾기와 오늘 저장 캐시는 새 이름으로 이어지지 않습니다.
 */
function renameForm(password, oldName, newName) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
        checkAdminPassword_(password);
        const from = String(oldName || '').trim();
        const to = validateFormName_(newName);
        if (from === to) return { success: false, message: '지금 이름과 같습니다.' };
        const target = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        const list = formListRows_(target);
        const entry = list.rows.find((row) => row.name === from);
        const sheet = target.getSheetByName(from);
        if (!entry || !sheet) return { success: false, message: `'${from}' 양식을 찾을 수 없습니다.` };
        if (target.getSheetByName(to) || list.rows.some((row) => row.name === to)) {
            return { success: false, message: `'${to}' 이름의 양식(시트)이 이미 있습니다.` };
        }
        sheet.setName(to);
        list.sheet.getRange(entry.rowNumber, 1).setValue(to);
        SpreadsheetApp.flush();

        const revisionCell = list.sheet.getRange(entry.rowNumber, 3).getValue();
        const revision = revisionCell instanceof Date ? revisionCell.toISOString() : String(revisionCell);
        const cachePublish = enqueueFirebaseFormPublish(to, revision, 'gas-rename', from);
        return { success: true, oldName: from, sheetName: to, cachePublish: cachePublish };
    } catch (error) {
        console.error('양식 이름 변경 실패', error);
        return { success: false, message: error.message };
    } finally {
        lock.releaseLock();
    }
}
