/**
 * MAIO Google Drive Service
 * Quản lý xác thực OAuth 2.0 (Google Identity Services) và đồng bộ tệp tin qua Google Drive API v3.
 */

// Cấu hình dự phòng mặc định nếu file gdrive-config.js chưa kịp tải hoặc bị chặn cache
const DEFAULT_GDRIVE_CONFIG = {
  clientId: "429965167454-7p2a5fodhue357s10chcussc8u45ufn0.apps.googleusercontent.com",
  apiKey: "AIzaSyAVqM4ADNcwXo-43eV-qf-oNaCHpD26qqo",
  appFolderName: "MAIO_Data",
  scopes: "https://www.googleapis.com/auth/drive.file https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/userinfo.email"
};

export class GoogleDriveService {
  constructor(config = window.MAIO_GDRIVE_CONFIG) {
    this.config = Object.assign({}, DEFAULT_GDRIVE_CONFIG, config || window.MAIO_GDRIVE_CONFIG || {});
    this.tokenClient = null;
    this.accessToken = null;
    this.currentUser = null;
    this.appFolderId = null;
    this.isInitialized = false;
    this.listeners = [];
  }

  /**
   * Đăng ký lắng nghe thay đổi trạng thái đăng nhập
   */
  onAuthStateChanged(callback) {
    this.listeners.push(callback);
    if (this.currentUser) {
      callback(this.currentUser);
    }
  }

  notifyAuthChange(user) {
    this.currentUser = user;
    this.listeners.forEach((cb) => cb(user));
  }

  /**
   * Khởi tạo Google Identity Services
   */
  async init() {
    if (this.isInitialized) return true;

    if (window.MAIO_GDRIVE_CONFIG) {
      this.config = Object.assign({}, DEFAULT_GDRIVE_CONFIG, this.config, window.MAIO_GDRIVE_CONFIG);
    }

    return new Promise((resolve, reject) => {
      const checkScript = () => {
        if (window.google && window.google.accounts && window.google.accounts.oauth2) {
          try {
            this.tokenClient = window.google.accounts.oauth2.initTokenClient({
              client_id: this.config.clientId,
              scope: this.config.scopes,
              callback: async (tokenResponse) => {
                if (tokenResponse && tokenResponse.access_token) {
                  // Kiểm tra xem đã được tích chọn cấp quyền Drive hay chưa
                  const hasDriveScope = window.google.accounts.oauth2.hasGrantedAnyScope(
                    tokenResponse,
                    'https://www.googleapis.com/auth/drive.file'
                  );

                  if (!hasDriveScope) {
                    alert('Lưu ý: Bạn chưa tích chọn ô cho phép MAIO tạo và quản lý tệp trên Google Drive. Vui lòng đăng nhập lại và tích chọn ô này để có thể đồng bộ dữ liệu.');
                    this.signOut();
                    return;
                  }

                  this.accessToken = tokenResponse.access_token;
                  const expiresInSec = Number(tokenResponse.expires_in) || 3500;
                  const expiresAt = Date.now() + Math.max(60, expiresInSec - 60) * 1000;
                  sessionStorage.setItem('maio_gdrive_token', this.accessToken);
                  sessionStorage.setItem('maio_gdrive_token_exp', String(expiresAt));
                  localStorage.setItem('maio_gdrive_token', this.accessToken);
                  localStorage.setItem('maio_gdrive_token_exp', String(expiresAt));
                  await this.fetchUserInfo();
                  if (this.currentUser) {
                    localStorage.setItem('maio_gdrive_user', JSON.stringify(this.currentUser));
                    if (this.currentUser.email) {
                      localStorage.setItem('maio_gdrive_last_email', this.currentUser.email);
                      localStorage.setItem(`maio_gdrive_consented_${this.currentUser.email.toLowerCase()}`, '1');
                    }
                  }
                  this.startTokenKeepAlive();
                  try {
                    await this.ensureAppFolder();
                  } catch (err) {
                    console.warn('Chưa tạo được thư mục:', err);
                  }
                  this.notifyAuthChange(this.currentUser);
                }
              },
            });

            // Khôi phục phiên người dùng nếu đã đăng nhập trước đó
            const savedUserJson = localStorage.getItem('maio_gdrive_user');
            const savedToken = sessionStorage.getItem('maio_gdrive_token') || localStorage.getItem('maio_gdrive_token');
            const savedExp = Number(sessionStorage.getItem('maio_gdrive_token_exp') || localStorage.getItem('maio_gdrive_token_exp') || 0);
            const isTokenValid =
              Boolean(savedToken) &&
              savedToken !== 'saved_session' &&
              savedToken !== 'offline_local_session' &&
              (!savedExp || Date.now() < savedExp);

            if (savedUserJson) {
              try {
                const savedUser = JSON.parse(savedUserJson);
                if (savedUser && savedUser.email && !savedUser.isOffline && isTokenValid) {
                  this.currentUser = savedUser;
                  this.accessToken = savedToken;
                  localStorage.setItem('maio_gdrive_last_email', savedUser.email);
                  this.startTokenKeepAlive();
                  this.notifyAuthChange(this.currentUser);
                  this.ensureAppFolder().catch((err) => {
                    if (String(err?.message || '').includes('[401]')) {
                      this.trySilentRefreshToken().then((ok) => {
                        if (!ok) this.signOut();
                      });
                    }
                  });
                } else if (savedUser && savedUser.email && !savedUser.isOffline) {
                  // Token hết hạn sau ~1h: thử gia hạn ngầm trước khi bắt người dùng đăng nhập lại
                  this.currentUser = savedUser;
                  localStorage.setItem('maio_gdrive_last_email', savedUser.email);
                  this.trySilentRefreshToken().then((refreshed) => {
                    if (refreshed && this.isSignedIn()) {
                      this.startTokenKeepAlive();
                      this.ensureAppFolder().catch(() => {});
                      this.notifyAuthChange(this.currentUser);
                    } else {
                      this.currentUser = null;
                      this.accessToken = null;
                      localStorage.removeItem('maio_gdrive_user');
                      sessionStorage.removeItem('maio_gdrive_token');
                      sessionStorage.removeItem('maio_gdrive_token_exp');
                      localStorage.removeItem('maio_gdrive_token');
                      localStorage.removeItem('maio_gdrive_token_exp');
                      this.notifyAuthChange(null);
                    }
                  });
                } else {
                  localStorage.removeItem('maio_gdrive_user');
                  sessionStorage.removeItem('maio_gdrive_token');
                  sessionStorage.removeItem('maio_gdrive_token_exp');
                  localStorage.removeItem('maio_gdrive_token');
                  localStorage.removeItem('maio_gdrive_token_exp');
                  this.notifyAuthChange(null);
                }
              } catch (e) {
                localStorage.removeItem('maio_gdrive_user');
                this.notifyAuthChange(null);
              }
            } else if (savedToken && isTokenValid) {
              this.accessToken = savedToken;
              this.fetchUserInfo()
                .then(() => {
                  if (this.currentUser) {
                    localStorage.setItem('maio_gdrive_user', JSON.stringify(this.currentUser));
                  }
                  return this.ensureAppFolder();
                })
                .then(() => this.notifyAuthChange(this.currentUser))
                .catch(() => {
                  this.signOut();
                });
            } else {
              // Bắt buộc đăng nhập Google Drive (không cho vào chế độ Offline trực tiếp)
              this.notifyAuthChange(null);
            }

            this.isInitialized = true;
            resolve(true);
          } catch (err) {
            this.initError = err;
            console.error('[MAIO Google Drive] initTokenClient Error:', err);
            this.notifyAuthChange(null);
            reject(err);
          }
        } else {
          scriptAttempts++;
          if (scriptAttempts > 60) {
            this.initError = new Error('Không thể tải thư viện Google Identity Services từ accounts.google.com sau 6 giây (có thể bị trình duyệt chặn hoặc mất mạng).');
            this.notifyAuthChange(null);
            resolve(false);
          } else {
            setTimeout(checkScript, 100);
          }
        }
      };

      let scriptAttempts = 0;
      checkScript();
    });
  }

  /**
   * Mở popup đăng nhập tài khoản Google
   */
  async signIn() {
    if (!this.tokenClient) {
      // Thử khởi tạo lại nếu script Google Identity Services tải chậm
      try {
        await this.init();
      } catch (e) {
        this.initError = e;
        console.warn('[MAIO Google Drive] Lỗi khởi tạo GIS:', e);
      }
    }

    if (!this.tokenClient) {
      const currentOrigin = window.location.origin;
      const detailError = this.initError ? `\n\nChi tiết lỗi kỹ thuật: ${this.initError.message || this.initError}` : '';

      throw new Error(
        `Google Identity Services chưa được khởi tạo thành công!${detailError}\n\n` +
        `Hướng dẫn khắc phục:\n` +
        `1. Bạn đã thêm email vào "Test users", nhưng BẮT BUỘC phải thêm URL website vào mục "Authorized JavaScript origins":\n` +
        `   • Truy cập: console.cloud.google.com -> APIs & Services -> Credentials\n` +
        `   • Bấm vào OAuth 2.0 Client ID của bạn\n` +
        `   • Cuộn xuống mục "Authorized JavaScript origins", bấm "+ ADD URI" và điền:\n` +
        `     ${currentOrigin}\n` +
        `   • Bấm nút SAVE (Lưu) ở cuối trang và đợi 1 - 2 phút.\n\n` +
        `2. Nếu dùng trình duyệt chặn quảng cáo (Brave, AdBlock), vui lòng tạm tắt để cho phép tải accounts.google.com.\n\n` +
        `(Mẹo: Bạn có thể bấm "Làm việc Cục bộ" để chọn file CPMS/Excel dùng ngay mà không cần kết nối Google Drive).`
      );
    }
    const hintEmail = this.currentUser?.email || localStorage.getItem('maio_gdrive_last_email') || '';
    const hasConsented = Boolean(
      hintEmail && localStorage.getItem(`maio_gdrive_consented_${hintEmail.toLowerCase()}`) === '1'
    );
    const reqOpts = {};
    if (hintEmail) reqOpts.hint = hintEmail;
    // Không ép prompt: 'consent' nếu đã cấp quyền trước đó để tránh hỏi lại quyền Drive mỗi lần đăng nhập
    reqOpts.prompt = hasConsented ? '' : (hintEmail ? '' : 'select_account');
    this.tokenClient.requestAccessToken(reqOpts);
  }

  /**
   * Đăng nhập chế độ Cục bộ (Offline) - lưu trữ trực tiếp trên máy tính
   */
  signInOffline(email = 'local_user@maio.local', name = 'Người dùng Cục bộ (Offline)') {
    this.currentUser = {
      email: 'local_user@maio.local',
      name: 'Người dùng Cục bộ (Offline)',
      picture: '',
      isOffline: true,
    };
    this.accessToken = 'offline_local_session';
    localStorage.setItem('maio_gdrive_user', JSON.stringify(this.currentUser));
    sessionStorage.setItem('maio_gdrive_token', this.accessToken);
    this.notifyAuthChange(this.currentUser);
    return this.currentUser;
  }

  /**
   * Đăng xuất khỏi Google Drive và quay về chế độ làm việc Local mặc định
   */
  signOut() {
    if (this.accessToken && window.google?.accounts?.oauth2 && !this.currentUser?.isOffline) {
      try {
        window.google.accounts.oauth2.revoke(this.accessToken, () => {});
      } catch (e) {
        console.warn('Lỗi thu hồi token Google:', e);
      }
    }
    const prevEmail = this.currentUser?.email || '';
    this.accessToken = null;
    this.currentUser = null;
    this.appFolderId = null;
    sessionStorage.removeItem('maio_gdrive_token');
    sessionStorage.removeItem('maio_gdrive_token_exp');
    localStorage.removeItem('maio_gdrive_token');
    localStorage.removeItem('maio_gdrive_token_exp');
    localStorage.removeItem('maio_gdrive_user');
    if (prevEmail) {
      localStorage.removeItem(`maio_online_projects_cache_${prevEmail}`);
    }
    localStorage.setItem('maio_auth_logout_at', String(Date.now()));
    this.notifyAuthChange(null);
  }

  async trySilentRefreshToken() {
    if (this.accessToken && this.isSignedIn()) return true;
    if (!this.tokenClient || !this.currentUser || this.currentUser.isOffline) return false;
    if (this._silentRefreshPromise) return this._silentRefreshPromise;
    if (this._lastSilentFailAt && Date.now() - this._lastSilentFailAt < 60000) return false;

    this._silentRefreshPromise = new Promise((resolve) => {
      const prevCallback = this.tokenClient.callback;
      let settled = false;
      const timer = setTimeout(() => {
        if (!settled) {
          settled = true;
          this.tokenClient.callback = prevCallback;
          this._silentRefreshPromise = null;
          this._lastSilentFailAt = Date.now();
          resolve(false);
        }
      }, 3500);

      this.tokenClient.callback = (tokenResponse) => {
        clearTimeout(timer);
        this.tokenClient.callback = prevCallback;
        this._silentRefreshPromise = null;
        if (!settled) {
          settled = true;
          if (tokenResponse && !tokenResponse.error && tokenResponse.access_token) {
            this._lastSilentFailAt = 0;
            this.accessToken = tokenResponse.access_token;
            const expiresInSec = Number(tokenResponse.expires_in || 3600);
            const expiresAt = Date.now() + expiresInSec * 1000;
            sessionStorage.setItem('maio_gdrive_token', this.accessToken);
            sessionStorage.setItem('maio_gdrive_token_exp', String(expiresAt));
            localStorage.setItem('maio_gdrive_token', this.accessToken);
            localStorage.setItem('maio_gdrive_token_exp', String(expiresAt));
            resolve(true);
          } else {
            this._lastSilentFailAt = Date.now();
            resolve(false);
          }
        }
      };

      try {
        const hintEmail = this.currentUser?.email || localStorage.getItem('maio_gdrive_last_email') || '';
        const reqOpts = { prompt: '' };
        if (hintEmail) reqOpts.hint = hintEmail;
        this.tokenClient.requestAccessToken(reqOpts);
      } catch (_) {
        clearTimeout(timer);
        this.tokenClient.callback = prevCallback;
        this._silentRefreshPromise = null;
        if (!settled) {
          settled = true;
          this._lastSilentFailAt = Date.now();
          resolve(false);
        }
      }
    });

    return this._silentRefreshPromise;
  }

  startTokenKeepAlive() {
    if (this._keepAliveTimer) return;
    const checkAndRefresh = () => {
      if (!this.currentUser || this.currentUser.isOffline) return;
      const savedExp = Number(sessionStorage.getItem('maio_gdrive_token_exp') || localStorage.getItem('maio_gdrive_token_exp') || 0);
      const remainingMs = savedExp ? savedExp - Date.now() : 0;
      if (!this.accessToken || !savedExp || remainingMs < 12 * 60 * 1000) {
        this.trySilentRefreshToken().catch(() => {});
      }
    };
    this._keepAliveTimer = setInterval(checkAndRefresh, 4 * 60 * 1000);
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'visible') {
        checkAndRefresh();
      }
    });
  }

  isSignedIn() {
    if (!this.accessToken || this.accessToken === 'saved_session' || this.accessToken === 'offline_local_session') {
      return false;
    }
    if (this.currentUser?.isOffline) return false;
    const savedExp = Number(sessionStorage.getItem('maio_gdrive_token_exp') || localStorage.getItem('maio_gdrive_token_exp') || 0);
    if (savedExp && Date.now() >= savedExp) {
      this.accessToken = null;
      sessionStorage.removeItem('maio_gdrive_token');
      sessionStorage.removeItem('maio_gdrive_token_exp');
      localStorage.removeItem('maio_gdrive_token');
      localStorage.removeItem('maio_gdrive_token_exp');
      return false;
    }
    return true;
  }

  /**
   * Lấy thông tin tài khoản người dùng từ Google
   */
  async fetchUserInfo() {
    if (!this.accessToken) return null;
    try {
      const res = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
        headers: { Authorization: `Bearer ${this.accessToken}` },
      });
      if (res.ok) {
        this.currentUser = await res.json();
        return this.currentUser;
      }
    } catch (e) {
      console.warn('Không thể lấy thông tin người dùng Google:', e);
    }
    return null;
  }

  /**
   * Tìm hoặc tự động tạo thư mục MAIO_Data trên Google Drive
   */
  async ensureAppFolder() {
    if (this.appFolderId) return this.appFolderId;
    if (!this.accessToken) return null;

    const folderName = this.config.appFolderName || 'MAIO_Data';
    const query = `mimeType='application/vnd.google-apps.folder' and name='${folderName}' and trashed=false`;

    try {
      const searchRes = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name)`,
        {
          headers: { Authorization: `Bearer ${this.accessToken}` },
        }
      );

      const searchData = await searchRes.json();
      if (searchData.files && searchData.files.length > 0) {
        this.appFolderId = searchData.files[0].id;
        return this.appFolderId;
      }

      // Chưa có thì tạo thư mục mới
      const createRes = await fetch('https://www.googleapis.com/drive/v3/files', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${this.accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          name: folderName,
          mimeType: 'application/vnd.google-apps.folder',
        }),
      });

      if (!createRes.ok) {
        let errMsg = '';
        try {
          const errData = await createRes.json();
          errMsg = errData?.error?.message || JSON.stringify(errData);
        } catch (_) {
          errMsg = await createRes.text();
        }
        throw new Error(`Không thể tạo thư mục [${createRes.status}]: ${errMsg}`);
      }

      const createData = await createRes.json();
      this.appFolderId = createData.id;
      return this.appFolderId;
    } catch (err) {
      console.error('Lỗi khi kiểm tra thư mục MAIO trên Google Drive:', err);
      throw err;
    }
  }

  /**
   * Liệt kê các thư mục con trực tiếp trong một thư mục cha
   */
  async findFoldersInParent(parentFolderId) {
    if (!this.accessToken) return [];
    const parentId = parentFolderId || this.appFolderId;
    if (!parentId) return [];
    const query = `mimeType='application/vnd.google-apps.folder' and '${parentId}' in parents and trashed=false`;
    try {
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name,modifiedTime)&orderBy=modifiedTime desc`,
        { headers: { Authorization: `Bearer ${this.accessToken}` } }
      );
      if (!res.ok) return [];
      const data = await res.json();
      return data.files || [];
    } catch (_) {
      return [];
    }
  }

  /**
   * Tìm một thư mục con theo tên trong thư mục cha
   */
  async findFolder(folderName, parentFolderId) {
    if (!this.accessToken) return null;
    const parentId = parentFolderId || this.appFolderId;
    const safeName = String(folderName || '').replace(/'/g, "\\'");
    const query = `mimeType='application/vnd.google-apps.folder' and name='${safeName}' and '${parentId}' in parents and trashed=false`;
    try {
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name)`,
        { headers: { Authorization: `Bearer ${this.accessToken}` } }
      );
      if (!res.ok) return null;
      const data = await res.json();
      return data.files && data.files.length > 0 ? data.files[0].id : null;
    } catch (_) {
      return null;
    }
  }

  /**
   * Tạo một thư mục con trong thư mục cha
   */
  async createFolder(folderName, parentFolderId) {
    if (!this.accessToken) return null;
    const parentId = parentFolderId || this.appFolderId;
    try {
      const res = await fetch('https://www.googleapis.com/drive/v3/files', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${this.accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          name: folderName,
          mimeType: 'application/vnd.google-apps.folder',
          parents: [parentId],
        }),
      });
      if (!res.ok) {
        throw new Error(`Không thể tạo thư mục "${folderName}" [${res.status}]`);
      }
      const data = await res.json();
      return data.id;
    } catch (e) {
      console.warn('Lỗi tạo thư mục Drive:', e);
      throw e;
    }
  }

  /**
   * Đảm bảo một chuỗi thư mục lồng nhau tồn tại trên Google Drive (có cache + chống race-condition)
   * Vd: ['01_QuanLy_DuAn', 'DuAn_CHC1', 'CPMS_Data']
   */
  async ensureFolderPath(pathSegments, rootFolderId = null, pathCache = null, inFlightMap = null) {
    await this.ensureAppFolder();
    let currentParent = rootFolderId || this.appFolderId;
    if (!currentParent) return null;

    let accPath = String(currentParent);
    for (const segment of pathSegments) {
      if (!segment) continue;
      accPath += '/' + segment;

      if (pathCache && pathCache.has(accPath)) {
        currentParent = pathCache.get(accPath);
        continue;
      }

      const resolveSegment = async () => {
        let folderId = await this.findFolder(segment, currentParent);
        if (!folderId) {
          folderId = await this.createFolder(segment, currentParent);
        }
        return folderId;
      };

      let folderId = null;
      if (inFlightMap) {
        if (!inFlightMap.has(accPath)) {
          inFlightMap.set(
            accPath,
            resolveSegment().finally(() => inFlightMap.delete(accPath))
          );
        }
        folderId = await inFlightMap.get(accPath);
      } else {
        folderId = await resolveSegment();
      }

      if (pathCache && folderId) {
        pathCache.set(accPath, folderId);
      }
      currentParent = folderId;
    }
    return currentParent;
  }

  /**
   * Danh sách các file dự án lưu trong thư mục MAIO_Data hoặc thư mục chỉ định
   */
  async listProjectFiles(targetFolderId = null) {
    await this.ensureAppFolder();
    const parentId = targetFolderId || this.appFolderId;
    if (!parentId) return [];

    const query = `'${parentId}' in parents and trashed=false`;
    const res = await fetch(
      `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(
        query
      )}&fields=files(id,name,mimeType,modifiedTime,size)&orderBy=modifiedTime desc`,
      {
        headers: { Authorization: `Bearer ${this.accessToken}` },
      }
    );

    if (!res.ok) {
      let errDetail = '';
      try {
        const errJson = await res.json();
        errDetail = errJson?.error?.message || JSON.stringify(errJson);
      } catch (_) {
        errDetail = await res.text();
      }
      throw new Error(`Lỗi tải danh sách file [${res.status}]: ${errDetail}`);
    }

    const data = await res.json();
    return data.files || [];
  }

  /**
   * Đọc nội dung file JSON từ Google Drive
   */
  async readJsonFile(fileId) {
    const res = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}?alt=media`, {
      headers: { Authorization: `Bearer ${this.accessToken}` },
    });
    if (!res.ok) {
      let errDetail = '';
      try {
        const errJson = await res.json();
        errDetail = errJson?.error?.message || JSON.stringify(errJson);
      } catch (_) {
        errDetail = await res.text();
      }
      throw new Error(`Lỗi đọc file [${res.status}]: ${errDetail}`);
    }
    return await res.json();
  }

  /**
   * Lưu hoặc ghi đè file JSON lên thư mục MAIO_Data hoặc targetFolderId
   */
  async saveJsonFile(fileName, dataObj, targetFolderId = null) {
    await this.ensureAppFolder();
    const parentId = targetFolderId || this.appFolderId;
    const files = await this.listProjectFiles(parentId);
    const existingFile = files.find((f) => f.name === fileName);

    const metadata = {
      name: fileName,
      mimeType: 'application/json',
      ...(!existingFile && { parents: [parentId] }),
    };

    const fileContent = JSON.stringify(dataObj, null, 2);
    const boundary = '-------314159265358979323846';
    const delimiter = `\r\n--${boundary}\r\n`;
    const closeDelimiter = `\r\n--${boundary}--`;

    const bodyParts = [
      delimiter,
      'Content-Type: application/json; charset=UTF-8\r\n\r\n',
      JSON.stringify(metadata),
      delimiter,
      'Content-Type: application/json; charset=UTF-8\r\n\r\n',
      fileContent,
      closeDelimiter,
    ];

    const multipartBlob = new Blob(bodyParts, { type: `multipart/related; boundary=${boundary}` });

    let url = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart';
    let method = 'POST';

    if (existingFile) {
      url = `https://www.googleapis.com/upload/drive/v3/files/${existingFile.id}?uploadType=multipart`;
      method = 'PATCH';
    }

    const res = await fetch(url, {
      method: method,
      headers: {
        Authorization: `Bearer ${this.accessToken}`,
      },
      body: multipartBlob,
    });

    if (!res.ok) {
      let errDetail = '';
      try {
        const errJson = await res.json();
        errDetail = errJson?.error?.message || JSON.stringify(errJson);
      } catch (_) {
        errDetail = await res.text();
      }
      throw new Error(`Lỗi lưu file lên Google Drive [${res.status}]: ${errDetail || res.statusText}`);
    }
    return await res.json();
  }

  /**
   * Upload hoặc ghi đè file nhị phân (PDF, Word, Excel, Ảnh, .cpms...) lên thư mục targetFolderId
   * Hỗ trợ truyền sẵn preloadedFiles để tránh gọi listProjectFiles lặp lại nhiều lần
   * Trả về { id, name, webViewLink }
   */
  async uploadBinaryFile(fileName, blobOrBuffer, mimeType = 'application/octet-stream', targetFolderId = null, preloadedFiles = null) {
    await this.ensureAppFolder();
    const parentId = targetFolderId || this.appFolderId;
    const existingFiles = Array.isArray(preloadedFiles) ? preloadedFiles : await this.listProjectFiles(parentId);
    const existingFile = existingFiles.find((f) => f.name === fileName);

    const metadata = {
      name: fileName,
      mimeType: mimeType || 'application/octet-stream',
      ...(!existingFile && { parents: [parentId] }),
    };

    const boundary = '-------314159265358979323846';
    const delimiter = `\r\n--${boundary}\r\n`;
    const closeDelimiter = `\r\n--${boundary}--`;

    const metaPart = new Blob([
      delimiter +
        'Content-Type: application/json; charset=UTF-8\r\n\r\n' +
        JSON.stringify(metadata) +
        delimiter +
        `Content-Type: ${mimeType || 'application/octet-stream'}\r\n\r\n`,
    ]);
    const endPart = new Blob([closeDelimiter]);
    const multipartBlob = new Blob([metaPart, blobOrBuffer, endPart], {
      type: `multipart/related; boundary=${boundary}`,
    });

    let url = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink,size,modifiedTime,md5Checksum';
    let method = 'POST';
    if (existingFile) {
      url = `https://www.googleapis.com/upload/drive/v3/files/${existingFile.id}?uploadType=multipart&fields=id,name,webViewLink,size,modifiedTime,md5Checksum`;
      method = 'PATCH';
    }

    const res = await fetch(url, {
      method,
      headers: {
        Authorization: `Bearer ${this.accessToken}`,
      },
      body: multipartBlob,
    });

    if (!res.ok) {
      let errDetail = '';
      try {
        const errJson = await res.json();
        errDetail = errJson?.error?.message || JSON.stringify(errJson);
      } catch (_) {
        errDetail = await res.text();
      }
      throw new Error(`Lỗi upload file "${fileName}" lên Drive [${res.status}]: ${errDetail || res.statusText}`);
    }

    const data = await res.json();
    if (!data.webViewLink && data.id) {
      data.webViewLink = `https://drive.google.com/file/d/${data.id}/view`;
    }
    if (!existingFile && Array.isArray(preloadedFiles) && data.id) {
      preloadedFiles.push({ id: data.id, name: data.name || fileName });
    }
    return data;
  }

  /**
   * Tải nội dung file nhị phân (Blob) từ Google Drive
   */
  async downloadBlobFile(fileId) {
    if (!this.accessToken) throw new Error('Chưa đăng nhập Google Drive.');
    const res = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}?alt=media`, {
      headers: { Authorization: `Bearer ${this.accessToken}` },
    });
    if (!res.ok) throw new Error(`Lỗi tải file nhị phân [${res.status}]`);
    return await res.blob();
  }

  /**
   * Liệt kê tất cả file và folder con trong một thư mục Drive
   */
  async listFolderContents(folderId) {
    if (!this.accessToken) return [];
    const query = `'${folderId}' in parents and trashed=false`;
    try {
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name,mimeType,size,modifiedTime)&pageSize=1000`,
        { headers: { Authorization: `Bearer ${this.accessToken}` } }
      );
      if (!res.ok) return [];
      const data = await res.json();
      return data.files || [];
    } catch (_) {
      return [];
    }
  }

  /**
   * Tìm tất cả file snapshot dự án trên Google Drive
   */
  async listProjectSnapshots() {
    if (!this.accessToken) return [];
    await this.ensureAppFolder();
    const query = `name contains 'MAIO_CPMS_Snapshot_' and mimeType='application/json' and trashed=false`;
    try {
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name,modifiedTime,parents)&orderBy=modifiedTime desc`,
        { headers: { Authorization: `Bearer ${this.accessToken}` } }
      );
      if (!res.ok) return [];
      const data = await res.json();
      return data.files || [];
    } catch (e) {
      console.warn('Lỗi tìm snapshot dự án:', e);
      return [];
    }
  }

  /**
   * Tìm tất cả file .cpms dự án trên Google Drive
   */
  async listCpmsFiles() {
    if (!this.accessToken) return [];
    const query = `name contains '.cpms' and trashed=false`;
    try {
      const res = await fetch(
        `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name,modifiedTime,parents)&orderBy=modifiedTime desc`,
        { headers: { Authorization: `Bearer ${this.accessToken}` } }
      );
      if (!res.ok) return [];
      const data = await res.json();
      return (data.files || []).filter((f) => String(f.name || '').toLowerCase().endsWith('.cpms'));
    } catch (e) {
      console.warn('Lỗi tìm file .cpms trên Drive:', e);
      return [];
    }
  }

  /**
   * Liệt kê danh sách các dự án duy nhất đang có bản sao lưu Online trên Google Drive
   */
  async listOnlineProjects() {
    const [snapshots, cpmsFiles] = await Promise.all([
      this.listProjectSnapshots(),
      this.listCpmsFiles(),
    ]);
    const byPrj = new Map();
    const byParentFolder = new Map();

    for (const f of snapshots) {
      const m = String(f.name || '').match(/^MAIO_CPMS_Snapshot_(.+)\.json$/i);
      const projectId = m ? m[1] : f.name;
      const parentId = Array.isArray(f.parents) && f.parents[0] ? f.parents[0] : '';
      if (!byPrj.has(projectId)) {
        const entry = {
          projectId,
          fileId: f.id,
          fileName: f.name,
          modifiedTime: f.modifiedTime,
          snapshotModifiedTime: f.modifiedTime,
          cpmsModifiedTime: '',
          sourceType: 'snapshot',
          parentFolderId: parentId,
          cpmsFileId: '',
          cpmsFileName: '',
        };
        byPrj.set(projectId, entry);
        if (parentId) byParentFolder.set(parentId, entry);
      }
    }

    for (const f of cpmsFiles) {
      const parentId = Array.isArray(f.parents) && f.parents[0] ? f.parents[0] : '';
      // Nếu file .cpms nằm cùng thư mục CPMS_Data với Snapshot JSON -> gộp chung thành 1 dự án Online duy nhất
      if (parentId && byParentFolder.has(parentId)) {
        const existingEntry = byParentFolder.get(parentId);
        if (!existingEntry.cpmsFileId) {
          existingEntry.cpmsFileId = f.id;
          existingEntry.cpmsFileName = f.name;
          existingEntry.cpmsModifiedTime = f.modifiedTime || '';
        }
        if (f.modifiedTime && (!existingEntry.modifiedTime || new Date(f.modifiedTime) > new Date(existingEntry.modifiedTime))) {
          existingEntry.modifiedTime = f.modifiedTime;
        }
        continue;
      }

      const m = String(f.name || '').match(/^MAIO_Data_(.+)\.cpms$/i);
      const projectId = m ? m[1] : String(f.name || '').replace(/\.cpms$/i, '');
      if (!byPrj.has(projectId)) {
        const entry = {
          projectId,
          fileId: f.id,
          fileName: f.name,
          modifiedTime: f.modifiedTime,
          sourceType: 'cpms',
          parentFolderId: parentId,
          cpmsFileId: f.id,
          cpmsFileName: f.name,
        };
        byPrj.set(projectId, entry);
        if (parentId) byParentFolder.set(parentId, entry);
      }
    }
    return Array.from(byPrj.values());
  }

  /**
   * Liệt kê toàn bộ tệp tin thực tế (không phải thư mục) mà MAIO đã tải lên Google Drive
   */
  async listAllDriveFiles() {
    if (!this.accessToken) return [];
    const results = [];
    let pageToken = '';
    const query = `mimeType!='application/vnd.google-apps.folder' and trashed=false`;
    try {
      do {
        const url = `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=nextPageToken,files(id,name,webViewLink,parents,size,modifiedTime)&pageSize=1000${pageToken ? `&pageToken=${encodeURIComponent(pageToken)}` : ''}`;
        const res = await fetch(url, {
          headers: { Authorization: `Bearer ${this.accessToken}` },
        });
        if (!res.ok) break;
        const data = await res.json();
        if (Array.isArray(data.files)) {
          results.push(...data.files);
        }
        pageToken = data.nextPageToken || '';
      } while (pageToken && results.length < 5000);
    } catch (e) {
      console.warn('Lỗi liệt kê toàn bộ file trên Drive:', e);
    }
    return results;
  }

  /**
   * Tìm ID thư mục dự án trên Google Drive (trong MAIO_Data/01_QuanLy_DuAn) mà không tạo mới thừa
   */
  async findProjectFolderId(project) {
    if (!this.accessToken || !project) return null;
    try {
      if (project.drive_folder_id) return project.drive_folder_id;
      const appId = this.appFolderId || await this.ensureAppFolder();
      if (!appId) return null;
      const qldaFolder = await this.findFolder('01_QuanLy_DuAn', appId);
      if (!qldaFolder?.id) return null;

      const folders = await this.findFoldersInParent(qldaFolder.id);
      const safeId = String(project.id || 'CHC1').replace(/[\/\\?%*:|"<>]/g, '_');
      const safeCode = String(project.code || '').replace(/[\/\\?%*:|"<>]/g, '_');
      const prjNameLower = String(project.name || '').toLowerCase();

      const matched =
        folders.find((f) => f.name === `DuAn_${safeId}`) ||
        (safeCode ? folders.find((f) => f.name === `DuAn_${safeCode}`) : null) ||
        (project.drive_folder_name ? folders.find((f) => f.name === project.drive_folder_name) : null) ||
        (folders.length === 1 && prjNameLower.includes('westlake') && folders[0].name === 'DuAn_CHC1' ? folders[0] : null) ||
        (folders.length === 1 ? folders[0] : null);

      return matched?.id || null;
    } catch (_) {
      return null;
    }
  }

  /**
   * Quét toàn bộ file bên trong cây thư mục dự án trên Google Drive, trả về kèm relativePath
   */
  async listProjectTreeFiles(projectFolderId) {
    if (!this.accessToken || !projectFolderId) return [];
    const files = [];
    const queue = [{ id: projectFolderId, relPath: '' }];
    const visited = new Set([projectFolderId]);

    const listChildrenPaged = async (folderId) => {
      const items = [];
      let pageToken = '';
      do {
        const query = `'${folderId}' in parents and trashed=false`;
        const url = `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=nextPageToken,files(id,name,mimeType,webViewLink,parents,size,modifiedTime)&pageSize=1000${pageToken ? `&pageToken=${encodeURIComponent(pageToken)}` : ''}`;
        const res = await fetch(url, { headers: { Authorization: `Bearer ${this.accessToken}` } });
        if (!res.ok) break;
        const data = await res.json();
        if (Array.isArray(data.files)) items.push(...data.files);
        pageToken = data.nextPageToken || '';
      } while (pageToken);
      return items;
    };

    try {
      while (queue.length > 0) {
        const batch = queue.splice(0, 14);
        const batchResults = await Promise.all(
          batch.map(async (node) => ({
            node,
            children: await listChildrenPaged(node.id),
          }))
        );
        for (const { node, children } of batchResults) {
          for (const item of children) {
            if (item.mimeType === 'application/vnd.google-apps.folder') {
              if (!visited.has(item.id)) {
                visited.add(item.id);
                const nextRel = node.relPath ? `${node.relPath}/${item.name}` : item.name;
                queue.push({ id: item.id, relPath: nextRel });
              }
            } else {
              files.push({
                ...item,
                parentId: node.id,
                relativePath: node.relPath,
              });
            }
          }
        }
      }
    } catch (err) {
      console.warn('Lỗi quét cây thư mục dự án trên Drive:', err);
    }
    return files;
  }

  /**
   * Lấy nhanh metadata của 1 file trên Drive (1 request nhẹ)
   */
  async getFileMeta(fileId) {
    if (!this.accessToken || !fileId) return null;
    try {
      const url = `https://www.googleapis.com/drive/v3/files/${encodeURIComponent(fileId)}?fields=id,name,size,modifiedTime,webViewLink,trashed,md5Checksum`;
      const res = await fetch(url, { headers: { Authorization: `Bearer ${this.accessToken}` } });
      if (!res.ok) return null;
      const data = await res.json();
      if (data?.trashed) return null;
      return data;
    } catch (_) {
      return null;
    }
  }

  /**
   * Lấy nhanh danh sách tối đa N file vừa cập nhật gần nhất trên Drive (chỉ 1 request) để phát hiện file bị sửa đổi
   */
  async listRecentDriveFiles(limit = 200) {
    if (!this.accessToken) return [];
    const query = `mimeType!='application/vnd.google-apps.folder' and trashed=false`;
    try {
      const url = `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&orderBy=modifiedTime desc&fields=files(id,name,webViewLink,parents,size,modifiedTime)&pageSize=${Math.min(1000, Math.max(1, limit))}`;
      const res = await fetch(url, { headers: { Authorization: `Bearer ${this.accessToken}` } });
      if (!res.ok) return [];
      const data = await res.json();
      return Array.isArray(data.files) ? data.files : [];
    } catch (_) {
      return [];
    }
  }

  /**
   * Tìm nhanh một nhóm file trên Drive theo danh sách tên file (1-2 request thay vì quét cả cây thư mục)
   */
  async findFilesByNames(fileNames = []) {
    if (!this.accessToken || !Array.isArray(fileNames) || fileNames.length === 0) return [];
    const uniqueNames = Array.from(new Set(fileNames.map((n) => String(n || '').trim()).filter(Boolean)));
    if (uniqueNames.length === 0) return [];
    const results = [];
    const chunkSize = 12;
    try {
      const chunks = [];
      for (let i = 0; i < uniqueNames.length; i += chunkSize) {
        chunks.push(uniqueNames.slice(i, i + chunkSize));
      }
      const chunkResponses = await Promise.all(
        chunks.map(async (chunk) => {
          const orClause = chunk.map((n) => `name='${n.replace(/'/g, "\\'")}'`).join(' or ');
          const query = `mimeType!='application/vnd.google-apps.folder' and trashed=false and (${orClause})`;
          const url = `https://www.googleapis.com/drive/v3/files?q=${encodeURIComponent(query)}&fields=files(id,name,webViewLink,parents,size,modifiedTime)&pageSize=200`;
          const res = await fetch(url, { headers: { Authorization: `Bearer ${this.accessToken}` } });
          if (!res.ok) return [];
          const data = await res.json();
          return Array.isArray(data.files) ? data.files : [];
        })
      );
      chunkResponses.forEach((arr) => results.push(...arr));
    } catch (err) {
      console.warn('Lỗi tìm nhanh file theo tên trên Drive:', err);
    }
    return results;
  }

  /**
   * Đưa một file trên Google Drive vào thùng rác (an toàn hơn xóa vĩnh viễn)
   */
  async trashFile(fileId) {
    if (!this.accessToken || !fileId) return false;
    const res = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}`, {
      method: 'PATCH',
      headers: {
        Authorization: `Bearer ${this.accessToken}`,
        'Content-Type': 'application/json',
      },
      body: JSON.stringify({ trashed: true }),
    });
    if (!res.ok) {
      throw new Error(`Không thể xóa file trên Drive [${res.status}]`);
    }
    return true;
  }

  /**
   * Đọc tóm tắt thông số của một dự án Online (Snapshot JSON hoặc .cpms) để so sánh với Local
   */
  async readOnlineProjectSummary(item) {
    if (!item || !item.fileId) return null;
    if (item.sourceType === 'cpms') {
      const blob = await this.downloadBlobFile(item.fileId);
      const fileObj = new File([blob], item.fileName || `${item.projectId}.cpms`);
      const { CPMSImporterExporter } = await import('./cpms-importer.js?v=6.2');
      const parsed = await CPMSImporterExporter.importCPMSFile(fileObj, { dryRun: true });
      const contracts = parsed.contracts || [];
      const payments = (parsed.payments || []).filter((p) => !p.is_header);
      const docs = parsed.documents || [];
      const sumGroup = (grp) =>
        contracts
          .filter((c) => c.group === grp && !c.parent_id && !c.is_cpb)
          .reduce((s, c) => s + (Number(c.contract_val) || 0), 0);
      return {
        project: parsed.projectData,
        contracts,
        payments,
        documents: docs,
        contractsCount: contracts.filter((c) => !c.is_cpb).length,
        paymentsCount: payments.length,
        docsCount: docs.length,
        totalValA: sumGroup('A'),
        totalValB: sumGroup('B'),
        modifiedTime: item.modifiedTime,
      };
    }

    const snap = await this.readJsonFile(item.fileId);
    const data = snap?.data || {};
    const prjId = item.projectId || snap?.active_project || data.projects?.[0]?.id;
    const prj = (data.projects || []).find((p) => p.id === prjId) || data.projects?.[0] || { id: prjId, name: prjId };
    const contracts = (data.contracts || []).filter((c) => !prjId || c.project_id === prjId);
    const payments = (data.payments || []).filter((p) => (!prjId || p.project_id === prjId) && !p.is_header);
    const docs = (data.documents || []).filter((d) => !prjId || d.project_id === prjId);
    const sumGroup = (grp) =>
      contracts
        .filter((c) => c.group === grp && !c.parent_id && !c.is_cpb)
        .reduce((s, c) => s + (Number(c.contract_val) || 0), 0);

    return {
      snapshot: snap,
      project: prj,
      contracts,
      payments,
      documents: docs,
      contractsCount: contracts.filter((c) => !c.is_cpb).length,
      paymentsCount: payments.length,
      docsCount: docs.length,
      totalValA: sumGroup('A'),
      totalValB: sumGroup('B'),
      modifiedTime: item.modifiedTime || snap?.exported_at || prj?.updated_at,
    };
  }

  /**
   * Tải đệ quy toàn bộ thư mục từ Drive về thư mục máy tính (FileSystemDirectoryHandle)
   */
  async downloadDriveFolderToLocal(driveFolderId, localDirHandle) {
    const items = await this.listFolderContents(driveFolderId);
    let downloadedCount = 0;

    for (const item of items) {
      if (item.mimeType === 'application/vnd.google-apps.folder') {
        const subDirHandle = await localDirHandle.getDirectoryHandle(item.name, { create: true });
        downloadedCount += await this.downloadDriveFolderToLocal(item.id, subDirHandle);
      } else {
        try {
          const blob = await this.downloadBlobFile(item.id);
          const fileHandle = await localDirHandle.getFileHandle(item.name, { create: true });
          const writable = await fileHandle.createWritable();
          await writable.write(blob);
          await writable.close();
          downloadedCount++;
        } catch (err) {
          console.warn(`Lỗi ghi file "${item.name}" về local:`, err);
        }
      }
    }
    return downloadedCount;
  }
}

if (!window.__MAIO_GDRIVE_SERVICE__) {
  window.__MAIO_GDRIVE_SERVICE__ = new GoogleDriveService();
}
export const gdrive = window.__MAIO_GDRIVE_SERVICE__;
