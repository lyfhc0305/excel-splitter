use std::fmt;

/// Recoverable failure. [`Error::Usage`] is a command-line mistake (exit 2).
/// [`Error::Cancelled`] means the user stopped the run and nothing was published.
#[derive(Debug)]
pub enum Error {
    Cancelled,
    Usage(String),
    Msg(String),
}

impl Error {
    pub fn msg(text: impl Into<String>) -> Self {
        Error::Msg(text.into())
    }

    pub fn usage(text: impl Into<String>) -> Self {
        Error::Usage(text.into())
    }

    pub fn is_usage(&self) -> bool {
        matches!(self, Error::Usage(_))
    }

    pub fn is_cancelled(&self) -> bool {
        matches!(self, Error::Cancelled)
    }
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Error::Cancelled => write!(f, "已取消拆分，未生成任何文件。"),
            Error::Usage(text) | Error::Msg(text) => write!(f, "{text}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<std::io::Error> for Error {
    fn from(err: std::io::Error) -> Self {
        Error::Msg(err.to_string())
    }
}

impl From<roxmltree::Error> for Error {
    fn from(err: roxmltree::Error) -> Self {
        Error::Msg(format!("无法解析工作簿 XML：{err}"))
    }
}

impl From<zip::result::ZipError> for Error {
    fn from(err: zip::result::ZipError) -> Self {
        Error::Msg(format!("无法读取 xlsx：{err}"))
    }
}

pub type Result<T> = std::result::Result<T, Error>;
