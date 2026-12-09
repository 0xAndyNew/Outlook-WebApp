use std::env;
use std::process::{Command, exit};

fn main() {
    let ld_lld = env::var_os("OUTLOOKWEB_LD_LLD")
        .expect("OUTLOOKWEB_LD_LLD environment variable not set");
    let status = Command::new(ld_lld)
        .args(env::args_os().skip(1))
        .status()
        .expect("failed to execute ld.lld.exe");
    exit(status.code().unwrap_or(1));
}
