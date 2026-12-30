package app.daftar.office;

import android.content.Context;
import android.database.Cursor;
import android.database.MatrixCursor;
import android.net.Uri;
import android.os.CancellationSignal;
import android.os.Handler;
import android.os.HandlerThread;
import android.os.ParcelFileDescriptor;
import android.os.ProxyFileDescriptorCallback;
import android.os.storage.StorageManager;
import android.provider.DocumentsContract;
import android.provider.DocumentsContract.Document;
import android.provider.DocumentsProvider;
import android.system.ErrnoException;
import android.system.OsConstants;
import android.util.Log;
import java.io.File;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.nio.file.Files;
import java.util.Arrays;
import java.util.Map;
import java.util.concurrent.ConcurrentHashMap;

/** The files of a phone, the good ones and the difficult ones. */
public class TestDocuments extends DocumentsProvider {
    private static final String AUTHORITY = "app.daftar.test.documents";
    private static final String[] COLUMNS = {
        Document.COLUMN_DOCUMENT_ID, Document.COLUMN_DISPLAY_NAME, Document.COLUMN_SIZE, Document.COLUMN_MIME_TYPE, Document.COLUMN_FLAGS,
    };
    private static final Map<String, Entry> entries = new ConcurrentHashMap<>();

    /**
     * kind: "plain", "readonly", "full" (there is no room for it), "slow" (an app that takes the bytes
     * through a pipe and puts them away later), "half" (such an app that loses a part and says nothing)
     */
    private static class Entry {
        final String name, kind;
        final File file;

        Entry(String name, String kind, File file) {
            this.name = name;
            this.kind = kind;
            this.file = file;
        }
    }

    /** @return the address of the new file, which like that of real ones has the name in it, whatever signs that has */
    static Uri add(Context context, String name, String kind, byte[] bytes) throws IOException {
        File file = File.createTempFile("document", null, context.getFilesDir());
        Files.write(file.toPath(), bytes);
        String id = "primary:Download/" + file.getName() + "/" + name;
        entries.put(id, new Entry(name, kind, file));
        return DocumentsContract.buildDocumentUri(AUTHORITY, id);
    }

    static byte[] read(Uri address) throws IOException {
        return Files.readAllBytes(entries.get(DocumentsContract.getDocumentId(address)).file.toPath());
    }

    /** Someone deletes it in another app. */
    static void remove(Uri address) {
        entries.remove(DocumentsContract.getDocumentId(address)).file.delete();
    }

    static boolean has(Uri address) {
        return entries.containsKey(DocumentsContract.getDocumentId(address));
    }

    private static Entry find(String id) throws FileNotFoundException {
        Entry entry = entries.get(id);
        if (entry == null) throw new FileNotFoundException("Missing file for " + id);
        return entry;
    }

    @Override
    public boolean onCreate() {
        return true;
    }

    @Override
    public Cursor queryRoots(String[] columns) {
        return new MatrixCursor(new String[0]);
    }

    @Override
    public Cursor queryChildDocuments(String parent, String[] columns, String order) {
        return new MatrixCursor(COLUMNS);
    }

    @Override
    public Cursor queryDocument(String id, String[] columns) throws FileNotFoundException {
        Entry entry = find(id);
        MatrixCursor answer = new MatrixCursor(COLUMNS);
        answer.addRow(new Object[] {
            id, entry.name, entry.file.length(), "application/octet-stream",
            Document.FLAG_SUPPORTS_DELETE | (entry.kind.equals("readonly") ? 0 : Document.FLAG_SUPPORTS_WRITE),
        });
        return answer;
    }

    @Override
    public void deleteDocument(String id) throws FileNotFoundException {
        find(id).file.delete();
        entries.remove(id);
    }

    @Override
    public ParcelFileDescriptor openDocument(String id, String mode, CancellationSignal signal) throws FileNotFoundException {
        Entry entry = find(id);
        if (!mode.contains("w") || entry.kind.equals("plain")) return ParcelFileDescriptor.open(entry.file, ParcelFileDescriptor.parseMode(mode));
        try {
            return entry.kind.equals("full") ? fullDisk() : toAnotherApp(entry);
        } catch (IOException error) {
            throw (FileNotFoundException) new FileNotFoundException().initCause(error);
        }
    }

    private ParcelFileDescriptor fullDisk() throws IOException {
        HandlerThread thread = new HandlerThread("full");
        thread.start();
        ProxyFileDescriptorCallback disk = new ProxyFileDescriptorCallback() {
            @Override
            public long onGetSize() {
                return 0;
            }

            @Override
            public int onWrite(long offset, int size, byte[] data) throws ErrnoException {
                throw new ErrnoException("write", OsConstants.ENOSPC);
            }

            @Override
            public void onRelease() {
                thread.quit();
            }
        };
        return getContext().getSystemService(StorageManager.class)
            .openProxyFileDescriptor(ParcelFileDescriptor.MODE_WRITE_ONLY, disk, new Handler(thread.getLooper()));
    }

    private static ParcelFileDescriptor toAnotherApp(Entry entry) throws IOException {
        ParcelFileDescriptor[] pipe = ParcelFileDescriptor.createReliablePipe();
        new Thread(() -> {
            try (ParcelFileDescriptor.AutoCloseInputStream from = new ParcelFileDescriptor.AutoCloseInputStream(pipe[0])) {
                byte[] bytes = readAll(from);
                Thread.sleep(1200);
                Files.write(entry.file.toPath(), entry.kind.equals("half") ? Arrays.copyOf(bytes, bytes.length / 2) : bytes);
            } catch (IOException | InterruptedException error) {
                Log.e("TestDocuments", entry.name, error);
            }
        }).start();
        return pipe[1];
    }

    private static byte[] readAll(java.io.InputStream from) throws IOException {
        java.io.ByteArrayOutputStream all = new java.io.ByteArrayOutputStream();
        byte[] some = new byte[1 << 16];
        for (int length; (length = from.read(some)) >= 0; ) all.write(some, 0, length);
        return all.toByteArray();
    }
}
