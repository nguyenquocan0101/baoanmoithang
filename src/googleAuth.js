// Google OAuth2 and Google Drive API integration

// Load GIS script dynamically if it hasn't loaded yet
export function ensureGisLoaded() {
  return new Promise((resolve, reject) => {
    if (window.google && window.google.accounts) {
      resolve();
    } else {
      const script = document.querySelector('script[src="https://accounts.google.com/gsi/client"]');
      if (script) {
        script.onload = () => resolve();
        script.onerror = () => reject(new Error("Failed to load Google GIS client."));
      } else {
        reject(new Error("Google GIS client script tag is missing in index.html."));
      }
    }
  });
}

// Get access token using Google Identity Services token client
export function requestGoogleAccessToken(clientId) {
  return new Promise(async (resolve, reject) => {
    try {
      await ensureGisLoaded();
      
      const tokenClient = window.google.accounts.oauth2.initTokenClient({
        client_id: clientId,
        scope: 'https://www.googleapis.com/auth/drive.file https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/userinfo.email',
        callback: (response) => {
          if (response.error) {
            reject(response);
          } else {
            resolve(response); // response contains access_token, expires_in
          }
        },
        error_callback: (err) => {
          reject(err);
        }
      });
      
      tokenClient.requestAccessToken({ prompt: 'consent' });
    } catch (error) {
      reject(error);
    }
  });
}

// Get user profile info (name, email, avatar) using userinfo endpoint
export async function fetchGoogleUserProfile(accessToken) {
  const res = await fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
    headers: {
      'Authorization': `Bearer ${accessToken}`
    }
  });
  if (!res.ok) {
    throw new Error('Failed to fetch user profile');
  }
  return await res.json();
}

// Upload buffer to Google Drive and convert to Google Sheets
export async function uploadExcelToGoogleDrive(accessToken, filename, excelBuffer) {
  // Construct metadata part
  const metadata = {
    name: filename,
    mimeType: 'application/vnd.google-apps.spreadsheet' // Tells Drive to convert to Google Sheets!
  };

  // Convert buffer to Blob
  const excelBlob = new Blob([excelBuffer], { 
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' 
  });

  // Construct multipart/related request body
  const boundary = 'foo_bar_baz_boundary';
  const delimiter = `\r\n--${boundary}\r\n`;
  const closeDelimiter = `\r\n--${boundary}--\r\n`;

  const metadataPart = 
    `Content-Type: application/json; charset=UTF-8\r\n\r\n` +
    JSON.stringify(metadata);

  // We read the blob as array buffer to join with metadata part in a final Uint8Array
  const reader = new FileReader();
  const fileArrayBuffer = await new Promise((resolve) => {
    reader.onload = (e) => resolve(e.target.result);
    reader.readAsArrayBuffer(excelBlob);
  });

  const encoder = new TextEncoder();
  const part1 = encoder.encode(
    delimiter + 
    metadataPart + 
    `\r\n--${boundary}\r\n` + 
    `Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n` +
    `Content-Transfer-Encoding: base64\r\n\r\n`
  );
  
  // Convert binary to base64 for reliable transmission in multipart
  const base64Content = btoa(
    new Uint8Array(fileArrayBuffer).reduce((data, byte) => data + String.fromCharCode(byte), '')
  );
  const part2 = encoder.encode(base64Content);
  const part3 = encoder.encode(closeDelimiter);

  // Combine into single buffer
  const multipartBody = new Uint8Array(part1.length + part2.length + part3.length);
  multipartBody.set(part1, 0);
  multipartBody.set(part2, part1.length);
  multipartBody.set(part3, part1.length + part2.length);

  const res = await fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Content-Type': `multipart/related; boundary=${boundary}`
    },
    body: multipartBody
  });

  if (!res.ok) {
    const errorText = await res.text();
    throw new Error(`Google Drive upload failed: ${errorText}`);
  }

  const fileInfo = await res.json();
  return fileInfo.id; // Returns Google Drive File ID
}

// Make Google Drive file readable by anyone with the link (public link sharing)
export async function makeGoogleDriveFilePublic(accessToken, fileId) {
  const res = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}/permissions`, {
    method: 'POST',
    headers: {
      'Authorization': `Bearer ${accessToken}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      role: 'writer',
      type: 'anyone'
    })
  });

  if (!res.ok) {
    const errorText = await res.text();
    throw new Error(`Google Drive permission sharing failed: ${errorText}`);
  }

  return await res.json();
}

// Fetch web view link for Google Drive file
export async function getGoogleDriveFileLink(accessToken, fileId) {
  const res = await fetch(`https://www.googleapis.com/drive/v3/files/${fileId}?fields=webViewLink`, {
    headers: {
      'Authorization': `Bearer ${accessToken}`
    }
  });

  if (!res.ok) {
    const errorText = await res.text();
    throw new Error(`Failed to get Google Drive file link: ${errorText}`);
  }

  const fileInfo = await res.json();
  return fileInfo.webViewLink;
}
