//! `.xls` and legacy `.et` files are not xlsx packages. Convert them with LibreOffice,
//! or on Windows with Excel / WPS, then split the converted workbook. Fidelity of that
//! step depends on the converter, the same as the Python tool.

use crate::error::{Error, Result};
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

pub fn convert_to_xlsx(input: &Path) -> Result<PathBuf> {
    let output_dir = unique_dir();
    std::fs::create_dir_all(&output_dir)?;
    let converted = try_libreoffice(input, &output_dir).or_else(|| try_windows_com(input, &output_dir));
    match converted {
        Some(path) => Ok(path),
        None => {
            let _ = std::fs::remove_dir_all(&output_dir);
            Err(Error::msg(
                "无法自动转换该文件。请安装 LibreOffice，或在 Windows 上安装 Excel/WPS 后重试。",
            ))
        }
    }
}

fn unique_dir() -> PathBuf {
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|duration| duration.as_nanos())
        .unwrap_or(0);
    std::env::temp_dir().join(format!("excel-splitter-{}-{nanos}", std::process::id()))
}

fn try_libreoffice(input: &Path, output_dir: &Path) -> Option<PathBuf> {
    let executable = which("soffice")
        .or_else(|| which("libreoffice"))
        .or_else(|| existing(PathBuf::from("/Applications/LibreOffice.app/Contents/MacOS/soffice")))
        .or_else(|| existing(PathBuf::from(r"C:\Program Files\LibreOffice\program\soffice.exe")))?;
    let profile = output_dir.join("lo-profile");
    let status = run_with_timeout(
        Command::new(executable)
            .arg(format!("-env:UserInstallation={}", path_to_uri(&profile)))
            .arg("--headless")
            .arg("--convert-to")
            .arg("xlsx")
            .arg("--outdir")
            .arg(output_dir)
            .arg(input)
            .stdout(Stdio::null())
            .stderr(Stdio::null()),
        Duration::from_secs(120),
    )
    .ok()?;
    if !status {
        return None;
    }
    let expected = output_dir.join(format!("{}.xlsx", input.file_stem()?.to_str()?));
    if expected.exists() {
        return Some(expected);
    }
    std::fs::read_dir(output_dir).ok()?.find_map(|entry| {
        let path = entry.ok()?.path();
        (path.extension().and_then(|ext| ext.to_str()) == Some("xlsx")).then_some(path)
    })
}

fn try_windows_com(input: &Path, output_dir: &Path) -> Option<PathBuf> {
    if !cfg!(windows) || which("powershell").is_none() {
        return None;
    }
    let output = output_dir.join(format!(
        "{}.xlsx",
        input.file_stem().and_then(|stem| stem.to_str()).unwrap_or("converted")
    ));
    let script = output_dir.join("convert_spreadsheet.ps1");
    std::fs::write(&script, POWERSHELL).ok()?;
    let ok = run_with_timeout(
        Command::new("powershell")
            .args([
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                &script.to_string_lossy(),
                &input.to_string_lossy(),
                &output.to_string_lossy(),
            ])
            .stdout(Stdio::null())
            .stderr(Stdio::null()),
        Duration::from_secs(120),
    )
    .ok()?;
    (ok && output.exists()).then_some(output)
}

fn run_with_timeout(command: &mut Command, limit: Duration) -> Result<bool> {
    let mut child = command.spawn()?;
    let started = Instant::now();
    loop {
        if let Some(status) = child.try_wait()? {
            return Ok(status.success());
        }
        if started.elapsed() > limit {
            let _ = child.kill();
            let _ = child.wait();
            return Ok(false);
        }
        std::thread::sleep(Duration::from_millis(200));
    }
}

fn which(name: &str) -> Option<PathBuf> {
    let paths = std::env::var_os("PATH")?;
    std::env::split_paths(&paths)
        .map(|dir| dir.join(name))
        .find(|path| path.is_file())
        .or_else(|| {
            if cfg!(windows) {
                std::env::split_paths(&paths)
                    .map(|dir| dir.join(format!("{name}.exe")))
                    .find(|path| path.is_file())
            } else {
                None
            }
        })
}

fn existing(path: PathBuf) -> Option<PathBuf> {
    path.is_file().then_some(path)
}

fn path_to_uri(path: &Path) -> String {
    let text = path.to_string_lossy().replace('\\', "/");
    if text.starts_with('/') {
        format!("file://{text}")
    } else {
        format!("file:///{text}")
    }
}

const POWERSHELL: &str = r#"
param([string]$InputPath, [string]$OutputPath)
$ErrorActionPreference = "Stop"
$progIds = @("Excel.Application", "Ket.Application", "ET.Application")
$app = $null
foreach ($progId in $progIds) {
    try { $app = New-Object -ComObject $progId; break } catch { $app = $null }
}
if ($null -eq $app) { throw "未找到可用的 Excel/WPS COM 转换器" }
$app.Visible = $false
$app.DisplayAlerts = $false
$workbook = $null
try {
    $app.AutomationSecurity = 3
    $workbook = $app.Workbooks.Open($InputPath, 0, $true)
    if ($workbook.HasVBProject) { throw "文件包含 VBA 宏，转换为 xlsx 会丢失宏。请先使用不含宏的副本。" }
    $workbook.SaveAs($OutputPath, 51)
} finally {
    if ($null -ne $workbook) { $workbook.Close($false) }
    $app.Quit()
}
"#;
