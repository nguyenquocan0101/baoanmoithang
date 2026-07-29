import React, { useState, useEffect, useMemo } from 'react';
import { generateExcel } from './excelGenerator';
import {
  requestGoogleAccessToken,
  fetchGoogleUserProfile,
  uploadExcelToGoogleDrive,
  makeGoogleDriveFilePublic,
  getGoogleDriveFileLink,
  ensureGisLoaded
} from './googleAuth';

function App() {
  // Date selection states (Default to current month)
  const today = new Date();
  const [month, setMonth] = useState(today.getMonth() + 1);
  const [year, setYear] = useState(today.getFullYear());
  
  // Custom holidays/exceptions list (day numbers)
  const [holidays, setHolidays] = useState([]);
  
  // Storage keys for persisting Google session
  const STORAGE_KEY_TOKEN = 'google_access_token';
  const STORAGE_KEY_PROFILE = 'google_user_profile';
  const STORAGE_KEY_EXPIRES = 'google_token_expires_at';

  const clearStoredAuth = () => {
    localStorage.removeItem(STORAGE_KEY_TOKEN);
    localStorage.removeItem(STORAGE_KEY_PROFILE);
    localStorage.removeItem(STORAGE_KEY_EXPIRES);
  };

  // Google Credentials OAuth states
  const [clientId, setClientId] = useState(() => localStorage.getItem('google_client_id') || import.meta.env.VITE_GOOGLE_CLIENT_ID || '');
  const [accessToken, setAccessToken] = useState('');
  const [userProfile, setUserProfile] = useState(null);
  
  // App UI states
  const [isGenerating, setIsGenerating] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [shareLink, setShareLink] = useState('');
  const [error, setError] = useState('');
  const [success, setSuccess] = useState('');

  // Check and restore stored Google session on app mount
  useEffect(() => {
    const storedToken = localStorage.getItem(STORAGE_KEY_TOKEN);
    const storedProfileStr = localStorage.getItem(STORAGE_KEY_PROFILE);
    const storedExpiresAt = localStorage.getItem(STORAGE_KEY_EXPIRES);

    if (storedToken && storedProfileStr && storedExpiresAt) {
      const expiresAtNum = parseInt(storedExpiresAt, 10);
      if (!isNaN(expiresAtNum) && expiresAtNum > Date.now()) {
        try {
          const profileObj = JSON.parse(storedProfileStr);
          setAccessToken(storedToken);
          setUserProfile(profileObj);
        } catch (e) {
          console.error('Failed to parse stored user profile', e);
          clearStoredAuth();
        }
      } else {
        // Token expired, clear storage
        clearStoredAuth();
      }
    }
  }, []);

  // Reset holidays when month or year changes
  useEffect(() => {
    setHolidays([]);
    setShareLink('');
    setSuccess('');
    setError('');
  }, [month, year]);

  // Compute calendar grid cells (Monday - Sunday Vietnamese layout)
  const calendarCells = useMemo(() => {
    const numDays = new Date(year, month, 0).getDate();
    const firstDay = new Date(year, month - 1, 1);
    const startDayOfWeek = firstDay.getDay(); // 0 = Sunday, 1 = Monday, ..., 6 = Saturday

    const cells = [];
    
    // Shift Sunday (0) to index 6, Monday (1) to index 0, ..., Saturday (6) to index 5
    const adjustedStart = startDayOfWeek === 0 ? 6 : startDayOfWeek - 1;
    
    // Fill empty slots before the 1st of the month
    for (let i = 0; i < adjustedStart; i++) {
      cells.push({ type: 'empty', id: `empty-${i}` });
    }

    // Add days
    for (let d = 1; d <= numDays; d++) {
      const date = new Date(year, month - 1, d);
      const dow = date.getDay();
      const isWeekend = dow === 0 || dow === 6; // Sun or Sat
      cells.push({
        type: 'day',
        id: `day-${d}`,
        day: d,
        dayOfWeek: dow,
        isWeekend,
        isHoliday: holidays.includes(d)
      });
    }
    
    return cells;
  }, [year, month, holidays]);

  // Toggle holiday status for a day
  const toggleHoliday = (day, isWeekend) => {
    if (isWeekend) return; // Weekends are automatically holidays/exceptions, no need to toggle
    setHolidays(prev => 
      prev.includes(day) ? prev.filter(d => d !== day) : [...prev, day]
    );
    setShareLink('');
    setSuccess('');
  };

  // Google Login Auth
  const handleGoogleLogin = async () => {
    setError('');
    setSuccess('');
    
    if (!clientId.trim()) {
      setError('Không tìm thấy Google Client ID. Vui lòng cấu hình VITE_GOOGLE_CLIENT_ID trong file .env.');
      return;
    }

    try {
      setIsGenerating(true);
      const authRes = await requestGoogleAccessToken(clientId);
      if (authRes.access_token) {
        setAccessToken(authRes.access_token);
        const profile = await fetchGoogleUserProfile(authRes.access_token);
        setUserProfile(profile);

        // Save to localStorage
        const expiresInSec = authRes.expires_in ? parseInt(authRes.expires_in, 10) : 3600;
        const expiresAtMs = Date.now() + expiresInSec * 1000;
        localStorage.setItem(STORAGE_KEY_TOKEN, authRes.access_token);
        localStorage.setItem(STORAGE_KEY_PROFILE, JSON.stringify(profile));
        localStorage.setItem(STORAGE_KEY_EXPIRES, expiresAtMs.toString());

        setSuccess(`Đã kết nối thành công với tài khoản Google: ${profile.name}`);
      }
    } catch (err) {
      console.error(err);
      setError('Đăng nhập Google thất bại. Vui lòng kiểm tra lại Client ID hoặc quyền kết nối mạng.');
    } finally {
      setIsGenerating(false);
    }
  };

  const handleSignOut = () => {
    setAccessToken('');
    setUserProfile(null);
    setShareLink('');
    clearStoredAuth();
    setSuccess('Đã đăng xuất tài khoản Google.');
  };

  // Download Excel File directly to local machine
  const handleDownloadExcel = async () => {
    setError('');
    setSuccess('');
    setIsGenerating(true);

    try {
      const filename = `BÁO ĂN THÁNG ${month} NĂM ${year}.xlsx`;
      const buffer = await generateExcel(year, month, holidays);
      
      const blob = new Blob([buffer], { 
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
      });
      
      const link = document.createElement('a');
      link.href = URL.createObjectURL(blob);
      link.download = filename;
      document.body.appendChild(link);
      link.click();
      document.body.removeChild(link);
      
      setSuccess(`Đã tạo và tải xuống thành công file: ${filename}`);
    } catch (err) {
      console.error(err);
      setError('Lỗi khi sinh file Excel. Vui lòng tải lại trang hoặc thử lại.');
    } finally {
      setIsGenerating(false);
    }
  };

  // Generate and Upload to Google Drive
  const handleUploadToSheets = async () => {
    setError('');
    setSuccess('');
    setShareLink('');
    
    if (!accessToken) {
      setError('Vui lòng đăng nhập Google trước khi thực hiện tải lên.');
      return;
    }

    setIsUploading(true);

    try {
      const filename = `BÁO ĂN THÁNG ${month} NĂM ${year}`;
      const buffer = await generateExcel(year, month, holidays);
      
      // 1. Upload to Drive and convert to Google Sheet
      const fileId = await uploadExcelToGoogleDrive(accessToken, filename, buffer);
      
      // 2. Share public permissions
      await makeGoogleDriveFilePublic(accessToken, fileId);
      
      // 3. Get share link
      const link = await getGoogleDriveFileLink(accessToken, fileId);
      
      setShareLink(link);
      setSuccess(`Đã tạo thành công Google Sheet và cấu hình chia sẻ công khai!`);
      
      // Open in new tab
      window.open(link, '_blank');
    } catch (err) {
      console.error(err);
      setError('Lỗi khi tải file lên Google Drive. Vui lòng đăng nhập lại hoặc kiểm tra kết nối mạng.');
    } finally {
      setIsUploading(false);
    }
  };

  // Copy share link to clipboard
  const handleCopyLink = () => {
    if (shareLink) {
      navigator.clipboard.writeText(shareLink);
      alert('Đã sao chép liên kết chia sẻ vào bộ nhớ tạm!');
    }
  };

  return (
    <div className="app-container">
      <h1>CÔNG CỤ TẠO SỔ BÁO ĂN</h1>
      <p className="subtitle">Tự động sinh bảng báo ăn chuẩn xác, loại bỏ Chủ Nhật/Thứ Bảy và đồng bộ Google Sheets</p>

      {/* Alert Banners */}
      {error && (
        <div className="alert alert-error">
          <svg width="20" height="20" fill="currentColor" viewBox="0 0 20 20">
            <path fillRule="evenodd" d="M18 10a8 8 0 11-16 0 8 8 0 0116 0zm-7 4a1 1 0 11-2 0 1 1 0 012 0zm-1-9a1 1 0 00-1 1v4a1 1 0 102 0V6a1 1 0 00-1-1z" clipRule="evenodd" />
          </svg>
          {error}
        </div>
      )}

      {success && (
        <div className="alert" style={{ background: 'rgba(16, 185, 129, 0.1)', color: 'var(--success)', border: '1px solid rgba(16, 185, 129, 0.2)' }}>
          <svg width="20" height="20" fill="currentColor" viewBox="0 0 20 20">
            <path fillRule="evenodd" d="M10 18a8 8 0 100-16 8 8 0 000 16zm3.707-9.293a1 1 0 00-1.414-1.414L9 10.586 7.707 9.293a1 1 0 00-1.414 1.414l2 2a1 1 0 001.414 0l4-4z" clipRule="evenodd" />
          </svg>
          {success}
        </div>
      )}

      {/* Google User Profile Banner */}
      {userProfile && (
        <div className="google-user-profile">
          <div className="user-info">
            <img src={userProfile.picture} alt={userProfile.name} className="user-avatar" referrerPolicy="no-referrer" />
            <div>
              <div className="user-name">{userProfile.name}</div>
              <div className="user-email">{userProfile.email}</div>
            </div>
          </div>
          <button className="btn-signout" onClick={handleSignOut}>Đăng xuất</button>
        </div>
      )}

      {/* Unified Card */}
      <div className="unified-card">
        <div className="card-header-row">
          <div className="card-title">
            <svg width="22" height="22" fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24">
              <path strokeLinecap="round" strokeLinejoin="round" d="M8 7V3m8 4V3m-9 8h10M5 21h14a2 2 0 002-2V7a2 2 0 00-2-2H5a2 2 0 00-2 2v12a2 2 0 002 2z" />
            </svg>
            <span>Thiết lập lịch học & Ngày nghỉ lễ</span>
          </div>
          
          <div className="month-picker-container">
            <select 
              value={month} 
              onChange={(e) => setMonth(Number(e.target.value))} 
              className="month-select"
            >
              {Array.from({ length: 12 }, (_, i) => i + 1).map(m => (
                <option key={m} value={m}>Tháng {m}</option>
              ))}
            </select>
            
            <select 
              value={year} 
              onChange={(e) => setYear(Number(e.target.value))} 
              className="month-select"
            >
              {Array.from({ length: 10 }, (_, i) => today.getFullYear() - 3 + i).map(y => (
                <option key={y} value={y}>Năm {y}</option>
              ))}
            </select>
          </div>
        </div>

        <p className="helper-text">
          Nhấp vào các ngày trong tuần (T2-T6) để thiết lập ngày nghỉ lễ ngoại lệ (ngày đó sẽ được loại bỏ cột hoàn toàn khỏi bảng tính Excel).
        </p>

        <div className="calendar-grid">
          <div className="day-header">T2</div>
          <div className="day-header">T3</div>
          <div className="day-header">T4</div>
          <div className="day-header">T5</div>
          <div className="day-header">T6</div>
          <div className="day-header">T7</div>
          <div className="day-header">CN</div>

          {calendarCells.map((cell) => {
            if (cell.type === 'empty') {
              return <div key={cell.id} className="day-cell empty" />;
            }
            
            let className = "day-cell";
            if (cell.isWeekend) className += " weekend";
            else if (cell.isHoliday) className += " holiday";

            return (
              <button
                key={cell.id}
                className={className}
                title={cell.isWeekend ? "Cuối tuần (Mặc định trống)" : "Click để chọn nghỉ lễ"}
                onClick={() => toggleHoliday(cell.day, cell.isWeekend)}
                type="button"
              >
                {cell.day}
              </button>
            );
          })}
        </div>

        <div className="calendar-legend">
          <div className="legend-item">
            <div className="legend-color active" />
            <span>Ngày học</span>
          </div>
          <div className="legend-item">
            <div className="legend-color weekend" />
            <span>Cuối tuần</span>
          </div>
          <div className="legend-item">
            <div className="legend-color holiday" />
            <span>Nghỉ lễ</span>
          </div>
        </div>
      </div>

      {/* Button Action Row */}
      <div className="button-row">
        <button 
          className="btn btn-secondary" 
          onClick={handleDownloadExcel}
          disabled={isGenerating || isUploading}
        >
          {isGenerating ? (
            <>
              <div className="spinner" />
              Đang khởi tạo...
            </>
          ) : (
            <>
              <svg width="20" height="20" fill="none" stroke="currentColor" strokeWidth="2" viewBox="0 0 24 24">
                <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4" />
              </svg>
              Tải Excel (.xlsx) về máy
            </>
          )}
        </button>

        {accessToken ? (
          <button 
            className="btn btn-primary" 
            onClick={handleUploadToSheets}
            disabled={isGenerating || isUploading}
          >
            {isUploading ? (
              <>
                <div className="spinner" />
                Đang đẩy lên Google...
              </>
            ) : (
              <>
                <svg width="20" height="20" fill="currentColor" viewBox="0 0 24 24">
                  <path d="M19.35 10.04C18.67 6.59 15.64 4 12 4 9.11 4 6.6 5.64 5.35 8.04 2.34 8.36 0 10.91 0 14c0 3.31 2.69 6 6 6h13c2.76 0 5-2.24 5-5 0-2.64-2.05-4.78-4.65-4.96zM17 13l-5 5-5-5h3V9h4v4h3z" />
                </svg>
                Tải lên Google Sheets
              </>
            )}
          </button>
        ) : (
          <button 
            className="btn btn-google" 
            onClick={handleGoogleLogin}
            disabled={isGenerating || isUploading}
          >
            <svg viewBox="0 0 24 24">
              <path fill="#4285F4" d="M22.56 12.25c0-.78-.07-1.53-.2-2.25H12v4.26h5.92c-.26 1.37-1.04 2.53-2.21 3.31v2.77h3.57c2.08-1.92 3.28-4.74 3.28-8.09z" />
              <path fill="#34A853" d="M12 23c2.97 0 5.46-.98 7.28-2.66l-3.57-2.77c-.98.66-2.23 1.06-3.71 1.06-2.86 0-5.29-1.93-6.16-4.53H2.18v2.84C3.99 20.53 7.7 23 12 23z" />
              <path fill="#FBBC05" d="M5.84 14.09c-.22-.66-.35-1.36-.35-2.09s.13-1.43.35-2.09V7.06H2.18C1.43 8.55 1 10.22 1 12s.43 3.45 1.18 4.94l2.85-2.22.81-.63z" />
              <path fill="#EA4335" d="M12 5.38c1.62 0 3.06.56 4.21 1.64l3.15-3.15C17.45 2.09 14.97 1 12 1 7.7 1 3.99 3.47 2.18 7.06l3.66 2.84c.87-2.6 3.3-4.52 6.16-4.52z" />
            </svg>
            Đăng nhập Google Drive
          </button>
        )}
      </div>

      {/* Share Link Card */}
      {shareLink && (
        <div className="share-card">
          <div className="share-title">
            <svg width="20" height="20" fill="currentColor" viewBox="0 0 20 20">
              <path fillRule="evenodd" d="M12.586 4.586a2 2 0 112.828 2.828l-3 3a2 2 0 01-2.828 0 1 1 0 00-1.414 1.414 4 4 0 005.656 0l3-3a4 4 0 00-5.656-5.656l-1.5 1.5a1 1 0 101.414 1.414l1.5-1.5zm-5 5a2 2 0 012.828 0 1 1 0 101.414-1.414 4 4 0 00-5.656 0l-3 3a4 4 0 105.656 5.656l1.5-1.5a1 1 0 10-1.414-1.414l-1.5 1.5a2 2 0 11-2.828-2.828l3-3z" clipRule="evenodd" />
            </svg>
            Google Sheet đã được tạo thành công!
          </div>
          <div className="share-desc">
            File Google Sheets đã được cấp quyền công khai (chế độ chỉnh sửa - edit). Bạn có thể sao chép liên kết bên dưới để gửi cho giáo viên hoặc người khác:
          </div>
          <div className="share-link-group">
            <div className="share-url">{shareLink}</div>
            <button className="btn btn-primary" style={{ padding: '10px 20px', fontSize: '0.85rem' }} onClick={handleCopyLink}>
              Sao chép
            </button>
            <button className="btn btn-secondary" style={{ padding: '10px 20px', fontSize: '0.85rem' }} onClick={() => window.open(shareLink, '_blank')}>
              Mở Sheet
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

export default App;
