use serde::{Deserialize, Serialize};
use std::fs;
use std::io::{BufRead, BufReader, Write};
use std::net::{TcpListener, TcpStream};
use std::path::PathBuf;
use std::thread;
use std::time::Duration;

#[derive(Debug, Serialize, Deserialize)]
struct ForwardPayload {
    token: String,
    files: Vec<String>,
}

pub struct SingleInstanceGuard {
    #[cfg(windows)]
    _mutex_handle: isize,
    lock_file: PathBuf,
}

impl Drop for SingleInstanceGuard {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.lock_file);
        #[cfg(windows)]
        unsafe {
            if self._mutex_handle != 0 {
                windows_sys::Win32::Foundation::CloseHandle(
                    self._mutex_handle as windows_sys::Win32::Foundation::HANDLE,
                );
            }
        }
    }
}

pub enum InstanceState {
    Primary(SingleInstanceGuard),
    ForwardedToExisting,
}

pub fn app_data_dir() -> PathBuf {
    let base = dirs::data_local_dir().unwrap_or_else(std::env::temp_dir);
    let dir = base.join("OutlookWeb");
    let _ = fs::create_dir_all(&dir);
    dir
}

/// Checks if another `OutlookWeb` instance is already running.
/// If so, forwards any CLI file arguments over local loopback IPC and signals the caller to exit.
/// Otherwise, starts the IPC listener and calls `on_files` whenever new files arrive.
pub fn acquire_or_forward<F>(cli_files: &[PathBuf], on_files: F) -> InstanceState
where
    F: Fn(Vec<PathBuf>) + Send + 'static,
{
    let lock_file = app_data_dir().join("instance.lock");

    #[cfg(windows)]
    let (mutex_handle, already_exists) = {
        use std::ffi::OsStr;
        use std::os::windows::ffi::OsStrExt;
        use windows_sys::Win32::Foundation::{ERROR_ALREADY_EXISTS, GetLastError};
        use windows_sys::Win32::System::Threading::CreateMutexW;

        let name: Vec<u16> = OsStr::new("Local\\OutlookWeb_SingleInstance_v1")
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        unsafe {
            let handle = CreateMutexW(std::ptr::null(), 0, name.as_ptr());
            let exists = GetLastError() == ERROR_ALREADY_EXISTS;
            (handle as isize, exists)
        }
    };

    #[cfg(not(windows))]
    let already_exists = false;

    if already_exists {
        if try_forward_to_primary(&lock_file, cli_files) {
            #[cfg(windows)]
            unsafe {
                if mutex_handle != 0 {
                    windows_sys::Win32::Foundation::CloseHandle(
                        mutex_handle as windows_sys::Win32::Foundation::HANDLE,
                    );
                }
            }
            return InstanceState::ForwardedToExisting;
        }
    }

    // Primary instance: start loopback IPC server
    if let Ok(listener) = TcpListener::bind("127.0.0.1:0")
        && let Ok(addr) = listener.local_addr()
    {
        let token = uuid::Uuid::new_v4().to_string();
        let _ = fs::write(&lock_file, format!("{}\n{}", addr.port(), token));

        thread::Builder::new()
            .name("outlook-single-instance-ipc".to_string())
            .spawn(move || {
                for stream in listener.incoming().flatten() {
                    let _ = stream.set_read_timeout(Some(Duration::from_secs(2)));
                    let mut reader = BufReader::new(&stream);
                    let mut line = String::new();
                    if reader.read_line(&mut line).is_ok()
                        && let Ok(payload) = serde_json::from_str::<ForwardPayload>(line.trim())
                        && payload.token == token
                    {
                        let paths: Vec<PathBuf> = payload
                            .files
                            .into_iter()
                            .map(PathBuf::from)
                            .collect();
                        on_files(paths);
                        let mut writer = stream;
                        let _ = writer.write_all(b"OK\n");
                        let _ = writer.flush();
                    }
                }
            })
            .ok();
    }

    InstanceState::Primary(SingleInstanceGuard {
        #[cfg(windows)]
        _mutex_handle: mutex_handle,
        lock_file,
    })
}

fn try_forward_to_primary(lock_file: &PathBuf, cli_files: &[PathBuf]) -> bool {
    let Ok(content) = fs::read_to_string(lock_file) else {
        return false;
    };
    let mut lines = content.lines();
    let Some(port_str) = lines.next() else {
        return false;
    };
    let Some(token) = lines.next() else {
        return false;
    };
    let Ok(port) = port_str.trim().parse::<u16>() else {
        return false;
    };

    let Ok(mut stream) =
        TcpStream::connect_timeout(&format!("127.0.0.1:{port}").parse().unwrap(), Duration::from_millis(1200))
    else {
        return false;
    };
    let _ = stream.set_read_timeout(Some(Duration::from_millis(1500)));
    let _ = stream.set_write_timeout(Some(Duration::from_millis(1500)));

    let payload = ForwardPayload {
        token: token.trim().to_string(),
        files: cli_files
            .iter()
            .map(|p| p.display().to_string())
            .collect(),
    };
    let Ok(mut json) = serde_json::to_string(&payload) else {
        return false;
    };
    json.push('\n');

    if stream.write_all(json.as_bytes()).is_err() {
        return false;
    }
    let _ = stream.flush();

    let mut resp = String::new();
    let mut reader = BufReader::new(stream);
    reader.read_line(&mut resp).is_ok() && resp.trim() == "OK"
}
