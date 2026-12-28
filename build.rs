use std::env;
use std::path::PathBuf;
use std::process::Command;

fn main() {
    println!("cargo:rerun-if-changed=assets/app.ico");
    println!("cargo:rerun-if-changed=assets/app.rc");

    let out_dir = PathBuf::from(env::var("OUT_DIR").expect("OUT_DIR not set"));
    let res_obj = out_dir.join("app_res.o");

    let status = Command::new("windres")
        .args([
            "assets/app.rc",
            "-O",
            "coff",
            "-o",
            res_obj.to_str().expect("valid utf-8 path"),
        ])
        .status()
        .expect("Failed to run windres to embed application icon");

    if !status.success() {
        panic!("windres exited with status: {status}");
    }

    println!("cargo:rustc-link-arg={}", res_obj.display());
}
