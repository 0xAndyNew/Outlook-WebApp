use anyhow::Result;
use std::path::PathBuf;

pub const APP_USER_MODEL_ID: &str = "OutlookWeb.App";

pub fn escape_xml(input: &str) -> String {
    let mut out = String::with_capacity(input.len());
    for ch in input.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&apos;"),
            c if c.is_control() && c != '\n' && c != '\t' => {}
            c => out.push(c),
        }
    }
    out
}

pub fn build_toast_xml(
    title: &str,
    subject: &str,
    preview: &str,
    logo_path: Option<&PathBuf>,
) -> String {
    let safe_title = escape_xml(title.trim());
    let safe_subject = escape_xml(subject.trim());
    let safe_preview = escape_xml(preview.trim());

    let logo_tag = match logo_path {
        Some(p) => {
            let p_str = p.display().to_string().replace('\\', "/");
            format!(
                r#"<image placement="appLogoOverride" src="file:///{}"/>"#,
                escape_xml(&p_str)
            )
        }
        None => String::new(),
    };

    let subject_tag = if safe_subject.is_empty() {
        String::new()
    } else {
        format!("<text>{safe_subject}</text>")
    };

    let preview_tag = if safe_preview.is_empty() {
        String::new()
    } else {
        format!("<text>{safe_preview}</text>")
    };

    format!(
        r#"<toast activationType="foreground" launch="focus"><visual><binding template="ToastGeneric">{logo_tag}<text>{safe_title}</text>{subject_tag}{preview_tag}</binding></visual><audio src="ms-winsoundevent:Notification.Mail"/></toast>"#
    )
}

#[cfg(windows)]
mod win_toast {
    use super::*;
    use crate::single_instance::app_data_dir;
    use std::ffi::OsStr;
    use std::os::windows::ffi::OsStrExt;
    use windows::Data::Xml::Dom::XmlDocument;
    use windows::Foundation::TypedEventHandler;
    use windows::UI::Notifications::{ToastNotification, ToastNotificationManager};
    use windows::Win32::UI::Shell::SetCurrentProcessExplicitAppUserModelID;
    use windows::core::{HSTRING, IInspectable, PCWSTR};
    use winreg::RegKey;
    use winreg::enums::*;

    pub fn ensure_notification_logo_png() -> Option<PathBuf> {
        let dir = app_data_dir();
        let png_path = dir.join("OutlookWeb.png");
        if std::fs::write(&png_path, crate::ui::ICON_256_PNG).is_ok() {
            Some(png_path)
        } else {
            None
        }
    }

    pub fn register_aumid_under_root(root: &RegKey, logo_path: Option<&PathBuf>) -> Result<()> {
        let key_path = format!("Software\\Classes\\AppUserModelId\\{APP_USER_MODEL_ID}");
        let (key, _) = root.create_subkey(&key_path)?;
        key.set_value("DisplayName", &"OutlookWeb")?;
        key.set_value("ShowInSettings", &1u32)?;
        if let Some(p) = logo_path {
            key.set_value("IconUri", &p.display().to_string())?;
        }
        // Ensure Windows Notification Settings allows banners & Action Center for OutlookWeb.App
        let notif_path = format!(
            "Software\\Microsoft\\Windows\\CurrentVersion\\Notifications\\Settings\\{APP_USER_MODEL_ID}"
        );
        if let Ok((nkey, _)) = root.create_subkey(&notif_path) {
            let _ = nkey.set_value("ShowInActionCenter", &1u32);
            let _ = nkey.set_value("Enabled", &1u32);
        }
        Ok(())
    }

    pub fn unregister_aumid_under_root(root: &RegKey) {
        let _ = root.delete_subkey_all(format!(
            "Software\\Classes\\AppUserModelId\\{APP_USER_MODEL_ID}"
        ));
        let _ = root.delete_subkey_all(format!(
            "Software\\Microsoft\\Windows\\CurrentVersion\\Notifications\\Settings\\{APP_USER_MODEL_ID}"
        ));
    }

    /// Initializes the Windows AppUserModelID for this process and registers display name + Fluent 3D icon
    /// under `HKCU\Software\Classes\AppUserModelId\OutlookWeb.App` so Windows 10/11 displays native toasts
    /// branded as `OutlookWeb` in Action Center.
    pub fn init_windows_notifications() {
        let logo = ensure_notification_logo_png();
        let hkcu = RegKey::predef(HKEY_CURRENT_USER);
        let _ = register_aumid_under_root(&hkcu, logo.as_ref());

        let aumid_w: Vec<u16> = OsStr::new(APP_USER_MODEL_ID)
            .encode_wide()
            .chain(std::iter::once(0))
            .collect();
        unsafe {
            let _ = SetCurrentProcessExplicitAppUserModelID(PCWSTR(aumid_w.as_ptr()));
        }
    }

    /// Shows a native Windows 10/11 Toast Notification in Action Center with mail sound and Fluent 3D icon.
    /// Renders up to 3 lines: Sender/Title (bold), Email Subject, and Email Body Summary/Preview.
    /// Invokes `on_click` when the user clicks the notification banner.
    pub fn show_windows_toast<F>(title: &str, subject: &str, preview: &str, on_click: F) -> Result<()>
    where
        F: Fn() + Send + Sync + 'static,
    {
        let logo = ensure_notification_logo_png();
        let xml_with_logo = build_toast_xml(title, subject, preview, logo.as_ref());

        let xml_doc = XmlDocument::new()
            .map_err(|e| anyhow::anyhow!("XmlDocument::new failed: {e}"))?;
        if xml_doc.LoadXml(&HSTRING::from(&xml_with_logo)).is_err() {
            let fallback_xml = build_toast_xml(title, subject, preview, None);
            xml_doc
                .LoadXml(&HSTRING::from(fallback_xml))
                .map_err(|e| anyhow::anyhow!("XmlDocument::LoadXml fallback failed: {e}"))?;
        }

        let toast = ToastNotification::CreateToastNotification(&xml_doc)
            .map_err(|e| anyhow::anyhow!("CreateToastNotification failed: {e}"))?;

        let handler = TypedEventHandler::<ToastNotification, IInspectable>::new(move |_, _| {
            on_click();
            Ok(())
        });
        let _ = toast.Activated(&handler);

        let notifier = ToastNotificationManager::CreateToastNotifierWithId(&HSTRING::from(
            APP_USER_MODEL_ID,
        ))
        .map_err(|e| anyhow::anyhow!("CreateToastNotifierWithId failed: {e}"))?;

        notifier
            .Show(&toast)
            .map_err(|e| anyhow::anyhow!("ToastNotifier::Show failed: {e}"))?;

        Ok(())
    }
}

#[cfg(windows)]
pub use win_toast::{
    init_windows_notifications, register_aumid_under_root, show_windows_toast,
    unregister_aumid_under_root,
};

#[cfg(not(windows))]
pub fn init_windows_notifications() {}

#[cfg(not(windows))]
pub fn show_windows_toast<F>(_title: &str, _subject: &str, _preview: &str, _on_click: F) -> Result<()>
where
    F: Fn() + Send + Sync + 'static,
{
    Ok(())
}
