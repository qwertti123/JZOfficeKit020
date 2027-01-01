package cn.jingzhuan.lib.office;

/**
 * 文档规模限额档案，与 Rust 核心的 {@code jz_office_core::limits::Profile} 一一对应。
 *
 * <p>核心与平台层各自校验同一批上限：核心决定解析结果，平台层决定解码时是否接受该结果。
 * 两边的数值必须保持一致，否则会出现「核心解析成功、平台层拒绝解码」的错配。
 *
 * <p>默认使用 {@link Profile#LARGE}，可预览上百 MiB、数百万单元格或上千页的文档；
 * 如果宿主需要严格复现旧版本的保守边界，可切回 {@link Profile#STANDARD}。
 */
public final class OfficeLimits {

    /** 限额档案，标识与核心协议一致 */
    public enum Profile {
        /** 历史保守上限（128 MiB 输入、5 万单元格、100 页幻灯片） */
        STANDARD(0),
        /** 大文件档案（默认）：1 GiB 输入、200 万单元格、2000 页幻灯片 */
        LARGE(1),
        /** 极限档案：接近 OOXML 与 Excel 格式理论上限 */
        EXTREME(2);

        private final int id;

        Profile(int id) {
            this.id = id;
        }

        public int id() {
            return id;
        }

        /** 跨语言协议名称，直接传给核心的 JNI 入口 */
        public String key() {
            switch (this) {
                case STANDARD:
                    return "standard";
                case EXTREME:
                    return "extreme";
                default:
                    return "large";
            }
        }

        public static Profile fromKey(String key) {
            if (key == null) return LARGE;
            String normalized = key.trim().toLowerCase(java.util.Locale.ROOT);
            if ("standard".equals(normalized) || "small".equals(normalized) || "default".equals(normalized)) {
                return STANDARD;
            }
            if ("extreme".equals(normalized) || "max".equals(normalized)) return EXTREME;
            return LARGE;
        }
    }

    private static volatile Profile current = Profile.LARGE;

    private OfficeLimits() {
    }

    /** 当前生效的档案（进程级，宿主可在打开大文件前切换） */
    public static Profile profile() {
        return current;
    }

    public static void setProfile(Profile profile) {
        current = profile == null ? Profile.LARGE : profile;
    }

    // ---------------------------------------------------------------- 输入与解压

    public static long maxInputBytes() {
        switch (current) {
            case STANDARD:
                return 128L * 1024 * 1024;
            case EXTREME:
                return 2048L * 1024 * 1024;
            default:
                return 1024L * 1024 * 1024;
        }
    }

    public static long maxExpandedBytes() {
        switch (current) {
            case STANDARD:
                return 256L * 1024 * 1024;
            case EXTREME:
                return 8192L * 1024 * 1024;
            default:
                return 2048L * 1024 * 1024;
        }
    }

    // ---------------------------------------------------------------- DOCX

    public static int maxSectionBlocks() {
        switch (current) {
            case STANDARD:
                return 500;
            case EXTREME:
                return 100_000;
            default:
                return 20_000;
        }
    }

    public static int maxOutlineItems() {
        switch (current) {
            case STANDARD:
                return 500;
            case EXTREME:
                return 100_000;
            default:
                return 20_000;
        }
    }

    // ---------------------------------------------------------------- XLSX

    public static int maxSheets() {
        switch (current) {
            case STANDARD:
                return 32;
            case EXTREME:
                return 1024;
            default:
                return 255;
        }
    }

    public static int maxSheetElements() {
        switch (current) {
            case STANDARD:
                return 5_000;
            case EXTREME:
                return 500_000;
            default:
                return 50_000;
        }
    }

    /** 工作表最大行数（Excel 格式上限 1048576） */
    public static int maxRows() {
        switch (current) {
            case STANDARD:
                return 10_000;
            default:
                return 1_048_576;
        }
    }

    /** 工作表最大列数（Excel 格式上限 16384） */
    public static int maxColumns() {
        switch (current) {
            case STANDARD:
                return 256;
            default:
                return 16_384;
        }
    }

    /** 单个 XLSX 样式表（fonts/fills/borders/cellXfs）的条目上限 */
    public static int maxCellStyles() {
        switch (current) {
            case STANDARD:
                return 2_048;
            case EXTREME:
                return 32_768;
            default:
                return 8_192;
        }
    }

    /** 全工作簿单元格数量上限 */
    public static int maxCells() {
        switch (current) {
            case STANDARD:
                return 50_000;
            case EXTREME:
                return 20_000_000;
            default:
                return 2_000_000;
        }
    }

    /** 单个工作表合并区域数量上限 */
    public static int maxMerges() {
        switch (current) {
            case STANDARD:
                return 1_000;
            case EXTREME:
                return 1_000_000;
            default:
                return 100_000;
        }
    }

    /** 单元格预览文本保留的 UTF-16 码元数 */
    public static int maxCellPreview() {
        switch (current) {
            case STANDARD:
                return 4_096;
            case EXTREME:
                return 65_536;
            default:
                return 32_768;
        }
    }

    // ---------------------------------------------------------------- 搜索

    public static int maxSearchMatches() {
        switch (current) {
            case STANDARD:
                return 1_000;
            case EXTREME:
                return 1_000_000;
            default:
                return 100_000;
        }
    }

    // ---------------------------------------------------------------- 图片

    /** 单张图片解码后的边长上限（像素），随档案放大以支持高分辨率截图 */
    public static int maxImageDimension() {
        switch (current) {
            case STANDARD:
                return 4_096;
            case EXTREME:
                return 16_384;
            default:
                return 8_192;
        }
    }

    public static long maxImagePixels() {
        switch (current) {
            case STANDARD:
                return 8_000_000L;
            case EXTREME:
                return 64_000_000L;
            default:
                return 32_000_000L;
        }
    }
}
