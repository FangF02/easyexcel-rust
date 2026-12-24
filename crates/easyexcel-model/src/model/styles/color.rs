/// 对应 Java：无直接对应对象；Rust 架构扩展。 An ARGB color, e.g. `FFFF0000` for opaque red.
///
/// `argb == None && indexed == None && theme == None` means "automatic".
/// `indexed` (0..=65) and `theme` (0-based theme slot) remember the colour
/// source exactly as stored in the XLSX `styles.xml`, so a reader-only
/// consumer can mirror openpyxl's `Color.type == "indexed"/"theme"` rules
/// without guessing a palette/theme lookup. A value may carry one of the
/// three source kinds; `argb` is the only one written by our writer today.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub struct Color {
    pub argb: Option<u32>,
    pub indexed: Option<u8>,
    pub theme: Option<u8>,
}

impl Color {
    #[must_use]
    /// 对应 Java：无直接对应对象；Rust 架构扩展。
    pub const fn rgb(argb: u32) -> Self {
        Color { argb: Some(argb), indexed: None, theme: None }
    }
    #[must_use]
    /// 对应 Java：无直接对应对象；Rust 架构扩展。
    pub const fn indexed(index: u8) -> Self {
        Color { argb: None, indexed: Some(index), theme: None }
    }
    #[must_use]
    /// 对应 Java：无直接对应对象；Rust 架构扩展。
    pub const fn theme(index: u8) -> Self {
        Color { argb: None, indexed: None, theme: Some(index) }
    }
    #[must_use]
    /// 对应 Java：无直接对应对象；Rust 架构扩展。
    pub const fn is_auto(&self) -> bool {
        self.argb.is_none() && self.indexed.is_none() && self.theme.is_none()
    }
    pub const AUTO: Color = Color { argb: None, indexed: None, theme: None };
}
