//! `.xls` and legacy `.et` files are not xlsx packages. Convert them with LibreOffice,
//! or on Windows with Excel / WPS, then split the converted workbook. Fidelity of that
//! step depends on the converter, the same as the Python tool.

use crate::error::{Error, Result};
use std::io::Read;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};
use std::time::{Duration, Instant};

/// Converted `.xlsx` together with its temporary working directory; dropping this guard
/// cleans up the converted workbook, LibreOffice profile, and any helper scripts.
pub struct ConvertedFile {
    dir: PathBuf,
    path: PathBuf,
}

impl ConvertedFile {
    pub fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for ConvertedFile {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.dir);
    }
}

pub fn convert_to_xlsx(input: &Path) -> Result<ConvertedFile> {
    let abs_input = absolute_path(input);
    let output_dir = unique_dir();
    std::fs::create_dir_all(&output_dir)?;
    if let Some(path) = try_libreoffice(&abs_input, &output_dir) {
        return Ok(ConvertedFile {
            dir: output_dir,
            path,
        });
    }
    match try_windows_com(&abs_input, &output_dir) {
        Ok(Some(path)) => Ok(ConvertedFile {
            dir: output_dir,
            path,
        }),
        Ok(None) => {
            let _ = std::fs::remove_dir_all(&output_dir);
            Err(Error::msg(
                "无法自动转换该文件。请安装 LibreOffice，或在 Windows 上安装 Excel/WPS 后重试。",
            ))
        }
        Err(err) => {
            let _ = std::fs::remove_dir_all(&output_dir);
            Err(err)
        }
    }
}

fn absolute_path(path: &Path) -> PathBuf {
    let abs = if path.is_absolute() {
        path.to_path_buf()
    } else {
        std::env::current_dir()
            .map(|cwd| cwd.join(path))
            .unwrap_or_else(|_| path.to_path_buf())
    };
    #[cfg(windows)]
    {
        let text = abs.to_string_lossy();
        if let Some(stripped) = text.strip_prefix(r"\\?\") {
            return PathBuf::from(stripped);
        }
    }
    abs
}

fn unique_dir() -> PathBuf {
    let nanos = std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|duration| duration.as_nanos())
        .unwrap_or(0);
    std::env::temp_dir().join(format!("excel-splitter-{}-{nanos}", std::process::id()))
}

fn hide_window(command: &mut Command) -> &mut Command {
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        const CREATE_NO_WINDOW: u32 = 0x0800_0000;
        command.creation_flags(CREATE_NO_WINDOW);
    }
    command
}

fn try_libreoffice(input: &Path, output_dir: &Path) -> Option<PathBuf> {
    let executable = which("soffice")
        .or_else(|| which("libreoffice"))
        .or_else(|| {
            existing(PathBuf::from(
                "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            ))
        })
        .or_else(|| {
            existing(PathBuf::from(
                r"C:\Program Files\LibreOffice\program\soffice.exe",
            ))
        })?;
    let profile = output_dir.join("lo-profile");
    let mut cmd = Command::new(executable);
    hide_window(&mut cmd)
        .arg(format!("-env:UserInstallation={}", path_to_uri(&profile)))
        .arg("--headless")
        .arg("--convert-to")
        .arg("xlsx")
        .arg("--outdir")
        .arg(output_dir)
        .arg(input)
        .stdout(Stdio::null())
        .stderr(Stdio::piped());
    let (status, _stderr) = run_with_timeout(&mut cmd, Duration::from_secs(120)).ok()?;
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

fn try_windows_com(input: &Path, output_dir: &Path) -> Result<Option<PathBuf>> {
    if !cfg!(windows) || which("powershell").is_none() {
        return Ok(None);
    }
    let output = output_dir.join(format!(
        "{}.xlsx",
        input
            .file_stem()
            .and_then(|stem| stem.to_str())
            .unwrap_or("converted")
    ));
    let script = output_dir.join("convert_spreadsheet.ps1");
    let mut content = String::with_capacity(POWERSHELL.len() + 3);
    content.push('\u{FEFF}');
    content.push_str(POWERSHELL);
    if std::fs::write(&script, content.as_bytes()).is_err() {
        return Ok(None);
    }
    let mut cmd = Command::new("powershell");
    hide_window(&mut cmd)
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
        .stderr(Stdio::piped());
    let Ok((ok, stderr)) = run_with_timeout(&mut cmd, Duration::from_secs(120)) else {
        return Ok(None);
    };
    if ok && output.exists() {
        return Ok(Some(output));
    }
    if stderr.contains("VBA 宏") || stderr.contains("HasVBProject") {
        return Err(Error::msg(
            "文件包含 VBA 宏，转换为 xlsx 会丢失宏。请先使用不含宏的副本。",
        ));
    }
    Ok(None)
}

fn run_with_timeout(command: &mut Command, limit: Duration) -> Result<(bool, String)> {
    let mut child = command.spawn()?;
    let stderr_handle = child.stderr.take().map(|mut pipe| {
        std::thread::spawn(move || {
            let mut buf = Vec::new();
            let _ = pipe.read_to_end(&mut buf);
            String::from_utf8_lossy(&buf).into_owned()
        })
    });
    let started = Instant::now();
    let success = loop {
        if let Some(status) = child.try_wait()? {
            break status.success();
        }
        if started.elapsed() > limit {
            let _ = child.kill();
            let _ = child.wait();
            break false;
        }
        std::thread::sleep(Duration::from_millis(200));
    };
    let stderr = stderr_handle
        .and_then(|handle| handle.join().ok())
        .unwrap_or_default();
    Ok((success, stderr))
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
    let mut encoded = String::with_capacity(text.len() + 16);
    for (idx, &byte) in text.as_bytes().iter().enumerate() {
        let keep = byte.is_ascii_alphanumeric()
            || matches!(byte, b'/' | b'-' | b'_' | b'.' | b'~')
            || (byte == b':' && idx == 1);
        if keep {
            encoded.push(byte as char);
        } else {
            encoded.push_str(&format!("%{byte:02X}"));
        }
    }
    if encoded.starts_with('/') {
        format!("file://{encoded}")
    } else {
        format!("file:///{encoded}")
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

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn path_to_uri_encodes_spaces_and_unicode() {
        let uri = path_to_uri(Path::new(r"C:\Users\张 三\temp\lo-profile"));
        assert_eq!(
            uri,
            "file:///C:/Users/%E5%BC%A0%20%E4%B8%89/temp/lo-profile"
        );
    }

    #[test]
    fn converted_file_drop_cleans_parent_directory() {
        let dir = unique_dir();
        let profile = dir.join("lo-profile");
        std::fs::create_dir_all(&profile).unwrap();
        let xlsx = dir.join("a.xlsx");
        std::fs::write(&xlsx, b"x").unwrap();
        {
            let guard = ConvertedFile {
                dir: dir.clone(),
                path: xlsx.clone(),
            };
            assert_eq!(guard.path(), xlsx.as_path());
            assert!(profile.exists());
        }
        assert!(!dir.exists());
    }
}
