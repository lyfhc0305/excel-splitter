#![cfg_attr(all(windows, not(debug_assertions)), windows_subsystem = "windows")]

#[cfg(all(windows, not(debug_assertions)))]
fn attach_parent_console_if_needed() {
    const STD_OUTPUT_HANDLE: u32 = (-11i32) as u32;
    const STD_ERROR_HANDLE: u32 = (-12i32) as u32;
    const ATTACH_PARENT_PROCESS: u32 = u32::MAX;
    const INVALID_HANDLE_VALUE: isize = -1;

    #[link(name = "kernel32")]
    extern "system" {
        fn GetStdHandle(n_std_handle: u32) -> isize;
        fn AttachConsole(dw_process_id: u32) -> i32;
    }

    // SAFETY: Standard Win32 kernel32 FFI calls with no pointer arguments.
    unsafe {
        let out = GetStdHandle(STD_OUTPUT_HANDLE);
        let err = GetStdHandle(STD_ERROR_HANDLE);
        let has_out = out != 0 && out != INVALID_HANDLE_VALUE;
        let has_err = err != 0 && err != INVALID_HANDLE_VALUE;
        if !has_out && !has_err {
            AttachConsole(ATTACH_PARENT_PROCESS);
        }
    }
}

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.is_empty() {
        if let Err(err) = excel_splitter::gui::run() {
            eprintln!("无法启动界面：{err}");
            rfd::MessageDialog::new()
                .set_title("无法启动 Excel 拆表工具")
                .set_description(format!("界面初始化失败：{err}"))
                .set_level(rfd::MessageLevel::Error)
                .show();
            std::process::exit(1);
        }
        return;
    }

    #[cfg(all(windows, not(debug_assertions)))]
    attach_parent_console_if_needed();

    if let Err(err) = excel_splitter::cli::run(&args) {
        if err.is_usage() {
            eprintln!("{err}");
            std::process::exit(2);
        }
        eprintln!("拆分失败：{err}");
        std::process::exit(1);
    }
}
