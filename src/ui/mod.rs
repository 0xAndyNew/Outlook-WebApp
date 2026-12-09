pub const TOPBAR_HTML: &str = include_str!("topbar.html");
pub const READER_HTML: &str = include_str!("reader.html");
pub const READER_CSS: &str = include_str!("reader.css");
pub const READER_JS: &str = include_str!("reader.js");

pub const ICON_64_PNG: &[u8] = include_bytes!("../../assets/icon_64.png");
pub const ICON_256_PNG: &[u8] = include_bytes!("../../assets/icon.png");
pub const ICON_32_RGBA: &[u8] = include_bytes!("../../assets/icon_32.rgba");
pub const ICON_128_RGBA: &[u8] = include_bytes!("../../assets/icon_128.rgba");
pub const ICON_ICO: &[u8] = include_bytes!("../../assets/OutlookWeb.ico");

pub fn serve_asset(path: &str) -> (&'static str, &'static [u8]) {
    let clean = path.trim_start_matches('/');
    match clean {
        "topbar.html" => ("text/html; charset=utf-8", TOPBAR_HTML.as_bytes()),
        "reader.html" | "" => ("text/html; charset=utf-8", READER_HTML.as_bytes()),
        "reader.css" => ("text/css; charset=utf-8", READER_CSS.as_bytes()),
        "reader.js" => ("application/javascript; charset=utf-8", READER_JS.as_bytes()),
        "icon.png" => ("image/png", ICON_64_PNG),
        _ => ("text/plain; charset=utf-8", b"Not Found"),
    }
}
