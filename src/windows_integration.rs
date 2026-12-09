use crate::models::{ExtensionStatus, WindowsRegStatus};
use anyhow::{Context, Result};
use std::path::Path;

pub const APP_NAME: &str = "OutlookWeb";
pub const APP_DISPLAY_NAME: &str = "OutlookWeb (Microsoft 365 & Outlook Reader)";
pub const APP_DESCRIPTION: &str =
    "Ứng dụng Microsoft 365 Outlook tích hợp trình đọc file .msg, .eml, .pst, .ost viết bằng Rust";

pub const SUPPORTED_EXTENSIONS: &[(&str, &str, &str)] = &[
    (".msg", "OutlookWeb.msg", "Outlook Message File (OutlookWeb)"),
    (".eml", "OutlookWeb.eml", "Email Message File (OutlookWeb)"),
    (
        ".pst",
        "OutlookWeb.pst",
        "Outlook Personal Storage Table (OutlookWeb)",
    ),
    (
        ".ost",
        "OutlookWeb.ost",
        "Outlook Offline Storage Table (OutlookWeb)",
    ),
];

pub fn format_open_command(exe_path: &Path) -> String {
    format!("\"{}\" \"%1\"", exe_path.display())
}

#[cfg(windows)]
mod win_impl {
    use super::*;
    use std::ffi::OsStr;
    use std::os::windows::ffi::OsStrExt;
    use windows_sys::Win32::UI::Shell::{
        SHCNE_ASSOCCHANGED, SHCNF_IDLIST, SHChangeNotify, ShellExecuteW,
    };
    use windows_sys::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL;
    use winreg::RegKey;
    use winreg::enums::*;

    pub fn notify_shell_assoc_changed() {
        unsafe {
            SHChangeNotify(
                SHCNE_ASSOCCHANGED as i32,
                SHCNF_IDLIST,
                std::ptr::null(),
                std::ptr::null(),
            );
        }
    }

    pub fn ensure_ico_file() -> Option<std::path::PathBuf> {
        let dir = crate::single_instance::app_data_dir();
        let ico_path = dir.join("OutlookWeb.ico");
        if std::fs::write(&ico_path, crate::ui::ICON_ICO).is_ok() {
            Some(ico_path)
        } else {
            None
        }
    }

    /// Registers ProgIDs, OpenWithProgids, Capabilities, RegisteredApplications, and App Paths
    /// under the given Registry root key (normally `HKCU`).
    pub fn register_under_root(root: &RegKey, exe_path: &Path) -> Result<()> {
        let exe_str = exe_path.display().to_string();
        let exe_dir = exe_path
            .parent()
            .map(|p| p.display().to_string())
            .unwrap_or_default();
        let open_cmd = format_open_command(exe_path);
        let default_icon = ensure_ico_file()
            .map(|p| p.display().to_string())
            .unwrap_or_else(|| format!("{exe_str},0"));

        let classes = root
            .create_subkey("Software\\Classes")
            .context("Không thể mở HKCU\\Software\\Classes")?
            .0;

        // 1. Register each ProgID and associate with file extension OpenWithProgids
        for &(ext, prog_id, friendly_desc) in SUPPORTED_EXTENSIONS {
            let (prog_key, _) = classes.create_subkey(prog_id)?;
            prog_key.set_value("", &friendly_desc)?;
            prog_key.set_value("FriendlyTypeName", &friendly_desc)?;

            let (icon_key, _) = prog_key.create_subkey("DefaultIcon")?;
            icon_key.set_value("", &default_icon)?;

            let (cmd_key, _) = prog_key.create_subkey("shell\\open\\command")?;
            cmd_key.set_value("", &open_cmd)?;

            // Extension key + OpenWithProgids
            let (ext_key, _) = classes.create_subkey(ext)?;
            let existing_default: String = ext_key.get_value("").unwrap_or_default();
            if existing_default.trim().is_empty() {
                ext_key.set_value("", &prog_id)?;
            }
            let (ow_key, _) = ext_key.create_subkey("OpenWithProgids")?;
            ow_key.set_value(prog_id, &"")?;
        }

        // 2. Register Applications\OutlookWeb.exe for "Open with" dialog visibility
        let (app_class_key, _) = classes.create_subkey("Applications\\OutlookWeb.exe")?;
        app_class_key.set_value("FriendlyAppName", &APP_DISPLAY_NAME)?;
        let (app_cmd_key, _) = app_class_key.create_subkey("shell\\open\\command")?;
        app_cmd_key.set_value("", &open_cmd)?;
        let (sup_types_key, _) = app_class_key.create_subkey("SupportedTypes")?;
        for &(ext, _, _) in SUPPORTED_EXTENSIONS {
            sup_types_key.set_value(ext, &"")?;
        }

        // 3. Register Capabilities + RegisteredApplications (Windows Settings -> Default Apps)
        let cap_path = format!("Software\\{APP_NAME}\\Capabilities");
        let (cap_key, _) = root.create_subkey(&cap_path)?;
        cap_key.set_value("ApplicationName", &APP_DISPLAY_NAME)?;
        cap_key.set_value("ApplicationDescription", &APP_DESCRIPTION)?;

        let (assoc_key, _) = cap_key.create_subkey("FileAssociations")?;
        for &(ext, prog_id, _) in SUPPORTED_EXTENSIONS {
            assoc_key.set_value(ext, &prog_id)?;
        }

        let (reg_apps, _) = root.create_subkey("Software\\RegisteredApplications")?;
        reg_apps.set_value(APP_NAME, &cap_path)?;

        // 4. Register App Paths (so Windows recognizes OutlookWeb.exe globally)
        let (app_paths, _) = root.create_subkey(
            "Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\OutlookWeb.exe",
        )?;
        app_paths.set_value("", &exe_str)?;
        if !exe_dir.is_empty() {
            app_paths.set_value("Path", &exe_dir)?;
        }

        Ok(())
    }

    pub fn unregister_under_root(root: &RegKey) -> Result<()> {
        if let Ok(classes) = root.open_subkey_with_flags("Software\\Classes", KEY_ALL_ACCESS) {
            for &(ext, prog_id, _) in SUPPORTED_EXTENSIONS {
                let _ = classes.delete_subkey_all(prog_id);
                if let Ok(ext_key) = classes.open_subkey_with_flags(ext, KEY_ALL_ACCESS) {
                    let current: String = ext_key.get_value("").unwrap_or_default();
                    if current.eq_ignore_ascii_case(prog_id) {
                        let _ = ext_key.delete_value("");
                    }
                    if let Ok(ow) = ext_key.open_subkey_with_flags("OpenWithProgids", KEY_ALL_ACCESS)
                    {
                        let _ = ow.delete_value(prog_id);
                    }
                }
            }
            let _ = classes.delete_subkey_all("Applications\\OutlookWeb.exe");
        }

        if let Ok(reg_apps) =
            root.open_subkey_with_flags("Software\\RegisteredApplications", KEY_ALL_ACCESS)
        {
            let _ = reg_apps.delete_value(APP_NAME);
        }

        let _ = root.delete_subkey_all(format!("Software\\{APP_NAME}"));
        let _ = root.delete_subkey_all(
            "Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\OutlookWeb.exe",
        );
        crate::notifications::unregister_aumid_under_root(root);

        Ok(())
    }

    pub fn query_status_under_root(root: &RegKey, current_exe: &Path) -> WindowsRegStatus {
        let current_exe_str = current_exe.display().to_string();

        let is_registered = root
            .open_subkey("Software\\RegisteredApplications")
            .ok()
            .and_then(|k| k.get_value::<String, _>(APP_NAME).ok())
            .is_some();

        let registered_exe = root
            .open_subkey(
                "Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\OutlookWeb.exe",
            )
            .ok()
            .and_then(|k| k.get_value::<String, _>("").ok());

        let exe_matches = registered_exe
            .as_deref()
            .map(|r| r.eq_ignore_ascii_case(&current_exe_str))
            .unwrap_or(false);

        let mut extensions = Vec::new();
        for &(ext, prog_id, _) in SUPPORTED_EXTENSIONS {
            let prog_id_registered = root
                .open_subkey(format!("Software\\Classes\\{prog_id}\\shell\\open\\command"))
                .is_ok();

            let in_open_with = root
                .open_subkey(format!("Software\\Classes\\{ext}\\OpenWithProgids"))
                .ok()
                .and_then(|k| k.get_raw_value(prog_id).ok())
                .is_some();

            // Check Windows 10/11 Explorer UserChoice first, then HKCU\Software\Classes\.ext
            let user_choice_prog: Option<String> = root
                .open_subkey(format!(
                    "Software\\Microsoft\\Windows\\CurrentVersion\\Explorer\\FileExts\\{ext}\\UserChoice"
                ))
                .ok()
                .and_then(|k| k.get_value("ProgId").ok());

            let class_default: Option<String> = root
                .open_subkey(format!("Software\\Classes\\{ext}"))
                .ok()
                .and_then(|k| k.get_value("").ok());

            let effective = user_choice_prog.or(class_default).unwrap_or_default();
            let is_default = effective.eq_ignore_ascii_case(prog_id);

            extensions.push(ExtensionStatus {
                ext: ext.to_string(),
                prog_id_registered,
                in_open_with,
                is_default,
            });
        }

        WindowsRegStatus {
            is_registered,
            registered_exe,
            current_exe: current_exe_str,
            exe_matches,
            extensions,
        }
    }

    pub fn open_default_apps_ui() -> Result<()> {
        let verb: Vec<u16> = OsStr::new("open")
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        let target: Vec<u16> = OsStr::new("ms-settings:defaultapps")
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        unsafe {
            ShellExecuteW(
                std::ptr::null_mut(),
                verb.as_ptr(),
                target.as_ptr(),
                std::ptr::null(),
                std::ptr::null(),
                SW_SHOWNORMAL,
            );
        }
        Ok(())
    }

    pub fn open_external_url(url: &str) -> Result<()> {
        let verb: Vec<u16> = OsStr::new("open")
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        let target: Vec<u16> = OsStr::new(url)
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        unsafe {
            ShellExecuteW(
                std::ptr::null_mut(),
                verb.as_ptr(),
                target.as_ptr(),
                std::ptr::null(),
                std::ptr::null(),
                SW_SHOWNORMAL,
            );
        }
        Ok(())
    }

    pub fn default_install_dir() -> std::path::PathBuf {
        dirs::data_local_dir()
            .unwrap_or_else(std::env::temp_dir)
            .join("Programs")
            .join(APP_NAME)
    }

    pub fn start_menu_shortcut_path() -> Option<std::path::PathBuf> {
        dirs::data_dir().map(|d| {
            d.join("Microsoft")
                .join("Windows")
                .join("Start Menu")
                .join("Programs")
                .join(format!("{APP_NAME}.lnk"))
        })
    }

    pub fn desktop_shortcut_path() -> Option<std::path::PathBuf> {
        dirs::desktop_dir().map(|d| d.join(format!("{APP_NAME}.lnk")))
    }

    /// Registers `OutlookWeb` in Windows Installed Apps / Control Panel Programs & Features (`HKCU`).
    pub fn register_uninstall_under_root(
        root: &RegKey,
        install_dir: &Path,
        exe_path: &Path,
        ico_path: &Path,
        estimated_size_kb: u32,
    ) -> Result<()> {
        let key_path = format!("Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\{APP_NAME}");
        let (key, _) = root.create_subkey(&key_path)?;
        let exe_str = exe_path.display().to_string();
        let dir_str = install_dir.display().to_string();
        let ico_str = ico_path.display().to_string();

        key.set_value("DisplayName", &APP_DISPLAY_NAME)?;
        key.set_value("DisplayVersion", &env!("CARGO_PKG_VERSION"))?;
        key.set_value("Publisher", &APP_NAME)?;
        key.set_value("DisplayIcon", &ico_str)?;
        key.set_value("InstallLocation", &dir_str)?;
        key.set_value("UninstallString", &format!("\"{exe_str}\" --uninstall"))?;
        key.set_value(
            "QuietUninstallString",
            &format!("\"{exe_str}\" --uninstall --quiet"),
        )?;
        key.set_value("EstimatedSize", &estimated_size_kb)?;
        key.set_value("NoModify", &1u32)?;
        key.set_value("NoRepair", &1u32)?;
        key.set_value("Comments", &APP_DESCRIPTION)?;
        Ok(())
    }

    pub fn unregister_uninstall_under_root(root: &RegKey) -> Result<()> {
        let _ = root.delete_subkey_all(format!(
            "Software\\Microsoft\\Windows\\CurrentVersion\\Uninstall\\{APP_NAME}"
        ));
        if let Ok(run_key) = root.open_subkey_with_flags(
            "Software\\Microsoft\\Windows\\CurrentVersion\\Run",
            KEY_ALL_ACCESS,
        ) {
            let _ = run_key.delete_value(APP_NAME);
        }
        Ok(())
    }

    pub fn set_auto_start_under_root(root: &RegKey, exe_path: &Path, enabled: bool) -> Result<()> {
        let (run_key, _) =
            root.create_subkey("Software\\Microsoft\\Windows\\CurrentVersion\\Run")?;
        if enabled {
            let cmd = format!("\"{}\" --tray", exe_path.display());
            run_key.set_value(APP_NAME, &cmd)?;
        } else {
            let _ = run_key.delete_value(APP_NAME);
        }
        Ok(())
    }

    /// Creates a native Windows `.lnk` shortcut using COM `IShellLinkW` + `IPersistFile`
    /// (works reliably even when PowerShell script execution is disabled).
    pub fn create_windows_shortcut(
        lnk_path: &Path,
        target_exe: &Path,
        arguments: &str,
        working_dir: &Path,
        icon_path: &Path,
        description: &str,
    ) -> Result<()> {
        use windows::Win32::System::Com::{
            CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED, CoCreateInstance, CoInitializeEx,
            CoUninitialize, IPersistFile,
        };
        use windows::Win32::UI::Shell::{IShellLinkW, ShellLink};
        use windows::core::{Interface, PCWSTR};

        if let Some(parent) = lnk_path.parent() {
            let _ = std::fs::create_dir_all(parent);
        }

        let to_wide = |s: &str| -> Vec<u16> {
            OsStr::new(s).encode_wide().chain(std::iter::once(0)).collect()
        };

        let target_w = to_wide(&target_exe.display().to_string());
        let args_w = to_wide(arguments);
        let dir_w = to_wide(&working_dir.display().to_string());
        let icon_w = to_wide(&icon_path.display().to_string());
        let desc_w = to_wide(description);
        let lnk_w = to_wide(&lnk_path.display().to_string());

        unsafe {
            let hr = CoInitializeEx(None, COINIT_APARTMENTTHREADED);
            let should_uninit = hr.is_ok();

            let res: Result<()> = (|| {
                let shell_link: IShellLinkW =
                    CoCreateInstance(&ShellLink, None, CLSCTX_INPROC_SERVER)
                        .map_err(|e| anyhow::anyhow!("CoCreateInstance(ShellLink): {e}"))?;
                shell_link
                    .SetPath(PCWSTR(target_w.as_ptr()))
                    .map_err(|e| anyhow::anyhow!("SetPath: {e}"))?;
                if !arguments.is_empty() {
                    shell_link
                        .SetArguments(PCWSTR(args_w.as_ptr()))
                        .map_err(|e| anyhow::anyhow!("SetArguments: {e}"))?;
                }
                shell_link
                    .SetWorkingDirectory(PCWSTR(dir_w.as_ptr()))
                    .map_err(|e| anyhow::anyhow!("SetWorkingDirectory: {e}"))?;
                shell_link
                    .SetIconLocation(PCWSTR(icon_w.as_ptr()), 0)
                    .map_err(|e| anyhow::anyhow!("SetIconLocation: {e}"))?;
                shell_link
                    .SetDescription(PCWSTR(desc_w.as_ptr()))
                    .map_err(|e| anyhow::anyhow!("SetDescription: {e}"))?;

                let persist: IPersistFile = shell_link
                    .cast()
                    .map_err(|e| anyhow::anyhow!("cast IPersistFile: {e}"))?;
                persist
                    .Save(PCWSTR(lnk_w.as_ptr()), true)
                    .map_err(|e| anyhow::anyhow!("IPersistFile::Save: {e}"))?;
                Ok(())
            })();

            if should_uninit {
                CoUninitialize();
            }
            res
        }
    }

    fn show_msg_box(title: &str, text: &str, flags: u32) -> i32 {
        use windows_sys::Win32::UI::WindowsAndMessaging::MessageBoxW;
        let t_w: Vec<u16> = OsStr::new(title).encode_wide().chain(std::iter::once(0)).collect();
        let m_w: Vec<u16> = OsStr::new(text).encode_wide().chain(std::iter::once(0)).collect();
        unsafe { MessageBoxW(std::ptr::null_mut(), m_w.as_ptr(), t_w.as_ptr(), flags) }
    }

    /// Runs the standard Windows Uninstaller workflow (`OutlookWeb.exe --uninstall [--quiet]`).
    pub fn run_uninstaller(quiet: bool) -> Result<()> {
        use std::os::windows::process::CommandExt;
        use windows_sys::Win32::UI::WindowsAndMessaging::{
            IDYES, MB_ICONINFORMATION, MB_ICONQUESTION, MB_OK, MB_YESNO,
        };

        if !quiet {
            let answer = show_msg_box(
                "Gỡ cài đặt OutlookWeb",
                "Bạn có chắc chắn muốn gỡ cài đặt OutlookWeb khỏi máy tính này không?\n\nToàn bộ lối tắt, liên kết file (.msg, .eml, .pst, .ost) và mục đăng ký trong Windows sẽ được dọn sạch.",
                MB_YESNO | MB_ICONQUESTION,
            );
            if answer != IDYES {
                return Ok(());
            }
        }

        let remove_profile = if quiet {
            false
        } else {
            show_msg_box(
                "Xóa dữ liệu đăng nhập?",
                "Bạn có muốn xóa luôn dữ liệu phiên đăng nhập Microsoft 365 (%LOCALAPPDATA%\\OutlookWeb) không?\n\nChọn 'Yes' để xóa sạch hoàn toàn, hoặc 'No' để giữ lại phiên đăng nhập cho lần cài sau.",
                MB_YESNO | MB_ICONQUESTION,
            ) == IDYES
        };

        // 1. Terminate any other running OutlookWeb.exe process (excluding our own PID)
        let my_pid = std::process::id();
        let _ = std::process::Command::new("taskkill.exe")
            .args([
                "/F",
                "/IM",
                "OutlookWeb.exe",
                "/FI",
                &format!("PID ne {my_pid}"),
            ])
            .creation_flags(0x0800_0000) // CREATE_NO_WINDOW
            .status();

        // 2. Clean all HKCU Registry keys (file associations, Uninstall entry, Run auto-start)
        let hkcu = RegKey::predef(HKEY_CURRENT_USER);
        let _ = unregister_under_root(&hkcu);
        let _ = unregister_uninstall_under_root(&hkcu);
        notify_shell_assoc_changed();

        // 3. Remove Start Menu & Desktop shortcuts
        if let Some(lnk) = start_menu_shortcut_path() {
            let _ = std::fs::remove_file(lnk);
        }
        if let Some(lnk) = desktop_shortcut_path() {
            let _ = std::fs::remove_file(lnk);
        }

        // 4. Determine install directory to self-delete cleanly after uninstaller exits
        let current_exe = std::env::current_exe().ok();
        let install_dir = current_exe
            .as_ref()
            .and_then(|p| p.parent())
            .map(|p| p.to_path_buf())
            .unwrap_or_else(default_install_dir);

        let profile_dir = crate::single_instance::app_data_dir();
        if remove_profile {
            let _ = std::fs::remove_dir_all(&profile_dir);
        } else {
            let _ = std::fs::remove_file(profile_dir.join("OutlookWeb.ico"));
            let _ = std::fs::remove_file(profile_dir.join("instance.lock"));
        }

        // Only self-delete folder if it actually looks like an OutlookWeb install folder
        // (safety check: never delete Downloads or Desktop if someone ran --uninstall from there!)
        let is_dedicated_install_dir = install_dir
            .file_name()
            .and_then(|n| n.to_str())
            .map(|n| n.eq_ignore_ascii_case(APP_NAME))
            .unwrap_or(false)
            && !install_dir.join("Cargo.toml").exists();

        if is_dedicated_install_dir {
            let dir_str = install_dir.display().to_string();
            let cleanup_cmd = format!(
                "ping 127.0.0.1 -n 3 >nul & rmdir /S /Q \"{}\"",
                dir_str
            );
            let _ = std::process::Command::new("cmd.exe")
                .args(["/C", &cleanup_cmd])
                .creation_flags(0x0800_0000) // CREATE_NO_WINDOW
                .spawn();
        }

        if !quiet {
            show_msg_box(
                "Gỡ cài đặt hoàn tất",
                "OutlookWeb đã được gỡ cài đặt thành công khỏi máy tính.",
                MB_OK | MB_ICONINFORMATION,
            );
        }
        Ok(())
    }
}

#[cfg(windows)]
pub use win_impl::{
    create_windows_shortcut, default_install_dir, desktop_shortcut_path, notify_shell_assoc_changed,
    open_default_apps_ui, open_external_url, query_status_under_root, register_under_root,
    register_uninstall_under_root, run_uninstaller, set_auto_start_under_root,
    start_menu_shortcut_path, unregister_under_root, unregister_uninstall_under_root,
};

#[cfg(windows)]
pub fn register_current_app() -> Result<WindowsRegStatus> {
    let exe = std::env::current_exe().context("Không xác định được đường dẫn OutlookWeb.exe")?;
    let hkcu = winreg::RegKey::predef(winreg::enums::HKEY_CURRENT_USER);
    win_impl::register_under_root(&hkcu, &exe)?;
    win_impl::notify_shell_assoc_changed();
    Ok(win_impl::query_status_under_root(&hkcu, &exe))
}

#[cfg(windows)]
pub fn unregister_current_app() -> Result<WindowsRegStatus> {
    let exe = std::env::current_exe().context("Không xác định được đường dẫn OutlookWeb.exe")?;
    let hkcu = winreg::RegKey::predef(winreg::enums::HKEY_CURRENT_USER);
    win_impl::unregister_under_root(&hkcu)?;
    win_impl::notify_shell_assoc_changed();
    Ok(win_impl::query_status_under_root(&hkcu, &exe))
}

#[cfg(windows)]
pub fn get_current_registration_status() -> Result<WindowsRegStatus> {
    let exe = std::env::current_exe().context("Không xác định được đường dẫn OutlookWeb.exe")?;
    let hkcu = winreg::RegKey::predef(winreg::enums::HKEY_CURRENT_USER);
    Ok(win_impl::query_status_under_root(&hkcu, &exe))
}

#[cfg(windows)]
pub fn ensure_registered_on_startup() -> WindowsRegStatus {
    let Ok(status) = get_current_registration_status() else {
        return WindowsRegStatus {
            is_registered: false,
            registered_exe: None,
            current_exe: String::new(),
            exe_matches: false,
            extensions: Vec::new(),
        };
    };
    if !status.is_registered || !status.exe_matches {
        if let Ok(updated) = register_current_app() {
            return updated;
        }
    }
    status
}

#[cfg(not(windows))]
pub fn register_current_app() -> Result<WindowsRegStatus> {
    anyhow::bail!("Đăng ký Windows Registry chỉ hỗ trợ trên Windows")
}

#[cfg(not(windows))]
pub fn unregister_current_app() -> Result<WindowsRegStatus> {
    anyhow::bail!("Đăng ký Windows Registry chỉ hỗ trợ trên Windows")
}

#[cfg(not(windows))]
pub fn get_current_registration_status() -> Result<WindowsRegStatus> {
    Ok(WindowsRegStatus {
        is_registered: false,
        registered_exe: None,
        current_exe: String::new(),
        exe_matches: false,
        extensions: Vec::new(),
    })
}

#[cfg(not(windows))]
pub fn ensure_registered_on_startup() -> WindowsRegStatus {
    get_current_registration_status().unwrap()
}

#[cfg(not(windows))]
pub fn open_default_apps_ui() -> Result<()> {
    Ok(())
}

#[cfg(not(windows))]
pub fn open_external_url(_url: &str) -> Result<()> {
    Ok(())
}
