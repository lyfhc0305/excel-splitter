fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.is_empty() {
        if let Err(err) = excel_splitter::gui::run() {
            eprintln!("无法启动界面：{err}");
            std::process::exit(1);
        }
        return;
    }
    if let Err(err) = excel_splitter::cli::run(&args) {
        if err.is_usage() {
            eprintln!("{err}");
            std::process::exit(2);
        }
        eprintln!("拆分失败：{err}");
        std::process::exit(1);
    }
}
