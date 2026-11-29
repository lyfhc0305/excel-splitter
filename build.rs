use std::path::{Path, PathBuf};
use std::process::Command;

fn main() {
    println!("cargo:rerun-if-changed=assets/app.rc");
    println!("cargo:rerun-if-changed=assets/AppIcon.ico");

    if std::env::var("CARGO_CFG_TARGET_OS").as_deref() != Ok("windows") {
        return;
    }

    let target = std::env::var("TARGET").unwrap_or_default();
    let out_dir = PathBuf::from(std::env::var_os("OUT_DIR").expect("OUT_DIR missing"));

    if target.ends_with("-gnu") || target.ends_with("-gnullvm") {
        let output = out_dir.join("app-res.o");
        let windres = std::env::var_os("WINDRES").unwrap_or_else(|| "windres".into());
        let status = Command::new(windres)
            .args(["-i", "assets/app.rc", "-o"])
            .arg(&output)
            .args(["-O", "coff", "-I", "."])
            .status()
            .expect("Windows resource compiler (windres) is required");
        assert!(status.success(), "windres resource compilation failed");
        println!(
            "cargo:rustc-link-arg-bin=excel-splitter={}",
            output.display()
        );
    } else if target.ends_with("-msvc") {
        let output = out_dir.join("app.res");
        let rc = find_msvc_rc(&target).expect("Windows SDK rc.exe is required");
        let status = Command::new(rc)
            .args(["/nologo", "/fo"])
            .arg(&output)
            .arg("assets/app.rc")
            .status()
            .expect("failed to invoke Windows SDK rc.exe");
        assert!(status.success(), "rc.exe resource compilation failed");
        println!(
            "cargo:rustc-link-arg-bin=excel-splitter={}",
            output.display()
        );
    }
}

fn find_msvc_rc(target: &str) -> Option<PathBuf> {
    if let Some(rc) = std::env::var_os("RC") {
        return Some(PathBuf::from(rc));
    }
    if Command::new("rc.exe")
        .arg("/?")
        .stdout(std::process::Stdio::null())
        .stderr(std::process::Stdio::null())
        .status()
        .is_ok()
    {
        return Some(PathBuf::from("rc.exe"));
    }
    let arch = if target.starts_with("aarch64") {
        "arm64"
    } else if target.starts_with("i686") {
        "x86"
    } else {
        "x64"
    };
    let kits_bin = Path::new(r"C:\Program Files (x86)\Windows Kits\10\bin");
    let mut versions: Vec<PathBuf> = std::fs::read_dir(kits_bin)
        .ok()?
        .filter_map(|e| e.ok().map(|e| e.path()))
        .filter(|p| p.is_dir())
        .collect();
    versions.sort();
    for ver in versions.into_iter().rev() {
        let candidate = ver.join(arch).join("rc.exe");
        if candidate.is_file() {
            return Some(candidate);
        }
    }
    let fallback = kits_bin.join(arch).join("rc.exe");
    fallback.is_file().then_some(fallback)
}
