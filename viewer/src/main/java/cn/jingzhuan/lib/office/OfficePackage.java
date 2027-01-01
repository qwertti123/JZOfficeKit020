package cn.jingzhuan.lib.office;

import android.content.Context;
import android.database.Cursor;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.net.Uri;
import android.provider.OpenableColumns;
import java.io.ByteArrayOutputStream;
import java.io.Closeable;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.InterruptedIOException;
import java.io.RandomAccessFile;
import java.util.HashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

final class OfficePackage implements Closeable {
    /** 输入与解压预算随限额档案变化，默认大文件档案（1 GiB / 2 GiB） */
    static long maxInput() {
        return OfficeLimits.maxInputBytes();
    }

    static long maxExpanded() {
        return OfficeLimits.maxExpandedBytes();
    }

    static int maxImageDimension() {
        return OfficeLimits.maxImageDimension();
    }
    static final class Image {
        final Bitmap bitmap;
        final long nextPixels;
        Image(Bitmap bitmap, long nextPixels) { this.bitmap = bitmap; this.nextPixels = nextPixels; }
    }
    final File file;
    final OfficeDocument document;
    private ZipFile zip;
    private final OfficeCache.Entry cache;
    private long readBytes;
    private final Map<String, Long> readSizes = new HashMap<>();

    /** 用已解码的模型包装缓存文件；缩略图等调用方先按首屏范围解析，再交给渲染层读图 */
    OfficePackage(OfficeCache.Entry cache, OfficeDocument document) {
        this.cache = cache; this.file = cache.getFile(); this.document = document;
    }

    /**
     * 把文档落到本进程的缓存文件，返回持有该文件的缓存条目，调用方负责 close。
     * 元数据速读与缩略图渲染只需要文件路径，不必走完整解析，因此单独暴露这一步。
     */
    static OfficeCache.Entry materialize(Context context, Uri uri) throws IOException {
        String scheme = uri.getScheme();
        if (!"content".equals(scheme) && !"file".equals(scheme)) throw new IOException("Only content:// and file:// URIs are supported");
        OfficeCache.Entry retained = "file".equals(scheme) && uri.getPath() != null
            ? OfficeCache.retain(new File(uri.getPath())) : null;
        OfficeCache.Entry cache = retained != null
            ? retained
            : OfficeCache.create(context.getCacheDir(), resolveCacheExtension(context, uri));
        File file = cache.getFile();
        boolean complete = false;
        try {
            checkCancelled();
            if (retained != null) {
                if (file.length() > maxInput()) throw new IOException("Document exceeds the input size limit");
            } else {
                try (InputStream input = "file".equals(scheme) ? OfficeCache.openInput(new File(uri.getPath())) : context.getContentResolver().openInputStream(uri);
                     FileOutputStream output = new FileOutputStream(file)) {
                    if (input == null) throw new IOException("Provider returned no stream");
                    byte[] buffer = new byte[32768];
                    long size = 0;
                    int count;
                    while ((count = input.read(buffer)) != -1) {
                        checkCancelled();
                        if ((size += count) > maxInput()) throw new IOException("Document exceeds the input size limit");
                        output.write(buffer, 0, count);
                    }
                }
            }
            checkCancelled();
            complete = true;
            return cache;
        } finally {
            if (!complete) {
                cache.close();
            }
        }
    }

    private static String resolveCacheExtension(Context context, Uri uri) {
        String ext = OfficeCache.resolveExtension(uri.getLastPathSegment(), null);
        if (!".tmp".equals(ext)) return ext;
        ext = OfficeCache.resolveExtension(uri.getPath(), null);
        if (!".tmp".equals(ext)) return ext;
        if ("content".equals(uri.getScheme())) {
            String displayName = null;
            try (Cursor cursor = context.getContentResolver().query(
                    uri, new String[] { OpenableColumns.DISPLAY_NAME }, null, null, null)) {
                if (cursor != null && cursor.moveToFirst()) {
                    displayName = cursor.getString(0);
                }
            } catch (RuntimeException ignored) { }
            String mimeType = null;
            try {
                mimeType = context.getContentResolver().getType(uri);
            } catch (RuntimeException ignored) { }
            return OfficeCache.resolveExtension(displayName, mimeType);
        }
        return ".tmp";
    }

    static OfficePackage open(Context context, Uri uri) throws IOException {
        OfficeCache.Entry cache = materialize(context, uri);
        boolean complete = false;
        try {
            verifyContainer(cache.getFile());
            OfficePackage opened = new OfficePackage(cache, DocumentDecoder.decode(NativeCore.parseCurrent(cache.getFile().getAbsolutePath(), false)));
            checkCancelled();
            complete = true;
            return opened;
        } finally {
            if (!complete) {
                cache.close();
            }
        }
    }

    /**
     * 打开前先确认文件确实是 Office 容器：
     * 0 字节或非 ZIP / 非 OLE2 的文件直接给出可读原因，避免一路走到原生层
     * 只看到一句 "Invalid Office ZIP: ... Missing ZIP end record"。
     */
    private static void verifyContainer(File file) throws IOException {
        long size = file.length();
        if (size <= 0) throw new IOException("文件为空（0 字节），没有可预览的内容");
        byte[] head = new byte[8];
        int read;
        try (RandomAccessFile probe = new RandomAccessFile(file, "r")) {
            read = probe.read(head);
        }
        boolean zip = read >= 2 && head[0] == 'P' && head[1] == 'K';
        boolean ole = read >= 8
                && (head[0] & 0xff) == 0xD0 && (head[1] & 0xff) == 0xCF
                && (head[2] & 0xff) == 0x11 && (head[3] & 0xff) == 0xE0
                && (head[4] & 0xff) == 0xA1 && (head[5] & 0xff) == 0xB1
                && (head[6] & 0xff) == 0x1A && (head[7] & 0xff) == 0xE1;
        if (zip || ole) return;
        throw new IOException("不是有效的 Office 文档：文件头既不是 OOXML 的 ZIP（PK），也不是 97-2003 的 OLE2 复合文件");
    }

    synchronized byte[] read(String part) throws IOException {
        checkCancelled();
        if (zip == null) zip = new ZipFile(file);
        ZipEntry entry = zip.getEntry(part);
        if (entry == null) throw new IOException("Missing document part: " + part);
        long limit = part.endsWith(".xml") || part.endsWith(".rels") ? 4L * 1024 * 1024 : 16L * 1024 * 1024;
        if (entry.getSize() > limit) throw new IOException("Document part or read budget exceeded");
        Long recorded = readSizes.get(part);
        long charged = recorded == null ? 0 : recorded;
        long partBytes = 0;
        try (InputStream input = zip.getInputStream(entry); ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            byte[] buffer = new byte[8192];
            int n;
            while ((n = input.read(buffer)) != -1) {
                checkCancelled();
                partBytes += n;
                if (partBytes > charged) {
                    readBytes += partBytes - charged;
                    charged = partBytes;
                    readSizes.put(part, charged);
                }
                if ((long) output.size() + n > limit || readBytes > maxExpanded()) throw new IOException("Document part or read budget exceeded");
                output.write(buffer, 0, n);
            }
            return output.toByteArray();
        }
    }

    Image image(String part, long pixelLimit) throws IOException {
        if (part == null) return new Image(null, Long.MAX_VALUE);
        byte[] bytes = read(part);
        BitmapFactory.Options options = new BitmapFactory.Options();
        options.inJustDecodeBounds = true;
        BitmapFactory.decodeByteArray(bytes, 0, bytes.length, options);
        if (options.outWidth <= 0 || options.outHeight <= 0) return new Image(null, Long.MAX_VALUE);
        options.inSampleSize = 1;
        while (sampledPixels(options) > pixelLimit
                || (options.outWidth + (long) options.inSampleSize - 1) / options.inSampleSize > maxImageDimension()
                || (options.outHeight + (long) options.inSampleSize - 1) / options.inSampleSize > maxImageDimension()) {
            if (options.inSampleSize >= 1 << 30) throw new IOException("Image dimensions exceed decode limit");
            options.inSampleSize *= 2;
        }
        long nextPixels = Long.MAX_VALUE;
        if (options.inSampleSize > 1) {
            options.inSampleSize /= 2;
            if ((options.outWidth + (long) options.inSampleSize - 1) / options.inSampleSize <= maxImageDimension()
                    && (options.outHeight + (long) options.inSampleSize - 1) / options.inSampleSize <= maxImageDimension()) {
                nextPixels = sampledPixels(options);
            }
            options.inSampleSize *= 2;
        }
        options.inJustDecodeBounds = false;
        options.inPreferredConfig = Bitmap.Config.ARGB_8888;
        checkCancelled();
        Bitmap bitmap = BitmapFactory.decodeByteArray(bytes, 0, bytes.length, options);
        if (bitmap != null && (long) bitmap.getWidth() * bitmap.getHeight() > pixelLimit) {
            bitmap.recycle();
            throw new IOException("Decoded image exceeds its visible-area pixel budget");
        }
        return new Image(bitmap, bitmap == null ? Long.MAX_VALUE : nextPixels);
    }

    private static long sampledPixels(BitmapFactory.Options options) {
        return ((options.outWidth + (long) options.inSampleSize - 1) / options.inSampleSize)
            * ((options.outHeight + (long) options.inSampleSize - 1) / options.inSampleSize);
    }

    static void checkCancelled() throws InterruptedIOException {
        if (Thread.currentThread().isInterrupted()) throw new InterruptedIOException("Document load cancelled");
    }

    synchronized void closeZip() throws IOException {
        if (zip != null) {
            try { zip.close(); }
            finally { zip = null; }
        }
    }

    @Override public synchronized void close() throws IOException {
        try { closeZip(); } finally { cache.close(); }
    }
}
