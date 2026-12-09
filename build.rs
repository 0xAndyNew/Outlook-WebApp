use std::env;
use std::fs;
use std::path::PathBuf;

fn find_webview2_loader(arch_dir: &str) -> Option<PathBuf> {
    // 1. Search inside CARGO_HOME/registry/src for webview2-com-sys-*/<arch>/WebView2Loader.dll
    let cargo_home = env::var_os("CARGO_HOME")
        .map(PathBuf::from)
        .or_else(|| env::var_os("USERPROFILE").map(|p| PathBuf::from(p).join(".cargo")))?;

    let reg_src = cargo_home.join("registry").join("src");
    let indices = fs::read_dir(&reg_src).ok()?;
    let mut best: Option<PathBuf> = None;

    for idx_entry in indices.flatten() {
        let Ok(crates) = fs::read_dir(idx_entry.path()) else {
            continue;
        };
        for crate_entry in crates.flatten() {
            let name = crate_entry.file_name();
            let name_str = name.to_string_lossy();
            if name_str.starts_with("webview2-com-sys-") {
                let candidate = crate_entry.path().join(arch_dir).join("WebView2Loader.dll");
                if candidate.is_file() {
                    // Prefer the highest version lexicographically
                    if best.as_ref().is_none_or(|b| candidate > *b) {
                        best = Some(candidate);
                    }
                }
            }
        }
    }
    best
}

fn target_profile_dir() -> Option<PathBuf> {
    let profile = env::var("PROFILE").ok()?;
    let target_dir = env::var_os("CARGO_TARGET_DIR")
        .map(PathBuf::from)
        .or_else(|| env::var_os("CARGO_MANIFEST_DIR").map(|d| PathBuf::from(d).join("target")))?;
    Some(target_dir.join(profile))
}

fn main() {
    println!("cargo:rerun-if-changed=build.rs");

    #[cfg(target_os = "windows")]
    {
        let target_arch = env::var("CARGO_CFG_TARGET_ARCH").unwrap_or_else(|_| "x86_64".into());
        let arch_dir = match target_arch.as_str() {
            "x86_64" => "x64",
            "x86" => "x86",
            "aarch64" => "arm64",
            _ => "x64",
        };

        if let Some(src_dll) = find_webview2_loader(arch_dir)
            && let Some(profile_dir) = target_profile_dir()
        {
            let _ = fs::create_dir_all(&profile_dir);
            let dest_dll = profile_dir.join("WebView2Loader.dll");
            let _ = fs::copy(&src_dll, &dest_dll);
        }
    }
}
