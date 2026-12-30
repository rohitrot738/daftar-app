package app.daftar.office;

import android.content.ContentProvider;
import android.content.ContentValues;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.view.inputmethod.InputConnection;
import java.util.concurrent.Callable;
import java.util.concurrent.FutureTask;
import java.util.concurrent.TimeUnit;
import org.json.JSONArray;

/** The tests run inside our app. This is how they reach the keyboard and the files of the test app. */
public class TestControl extends ContentProvider {
    @Override
    public Bundle call(String method, String arg, Bundle given) {
        Bundle answer = new Bundle();
        try {
            switch (method) {
                // What a file manager does with the file that someone has chosen. arg: its name
                case "addFile" -> {
                    String kind = given.getString("kind");
                    Uri address = TestDocuments.add(getContext(), arg, kind, given.getByteArray("bytes"));
                    getContext().grantUriPermission(getCallingPackage(), address, Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION
                        | Intent.FLAG_GRANT_READ_URI_PERMISSION | (kind.equals("readonly") ? 0 : Intent.FLAG_GRANT_WRITE_URI_PERMISSION));
                    answer.putParcelable("address", address);
                }
                // An app like WhatsApp lets ours read a file of its own, for now only.
                case "lend" -> {
                    Uri address = TestDocuments.add(getContext(), arg, "readonly", given.getByteArray("bytes"));
                    getContext().grantUriPermission(getCallingPackage(), address, Intent.FLAG_GRANT_READ_URI_PERMISSION);
                    answer.putParcelable("address", address);
                }
                case "readFile" -> answer.putByteArray("bytes", TestDocuments.read(Uri.parse(arg)));
                case "removeFile" -> TestDocuments.remove(Uri.parse(arg));
                case "hasFile" -> answer.putBoolean("has", TestDocuments.has(Uri.parse(arg)));
                // The keyboard does these steps, as slowly as a fast person.
                case "type" -> {
                    JSONArray steps = new JSONArray(arg);
                    for (int i = 0; i < steps.length(); i++) {
                        JSONArray step = steps.getJSONArray(i);
                        onMain(() -> {
                            TestKeyboard.current.send(step);
                            return null;
                        });
                        Thread.sleep(70);
                    }
                }
                case "keyboard" -> onMain(() -> {
                    TestKeyboard keyboard = TestKeyboard.current;
                    InputConnection app = keyboard == null ? null : keyboard.getCurrentInputConnection();
                    answer.putBoolean("shown", keyboard != null && keyboard.isInputViewShown());
                    if (app != null) {
                        answer.putString("before", String.valueOf(app.getTextBeforeCursor(1000, 0)));
                        answer.putString("after", String.valueOf(app.getTextAfterCursor(1000, 0)));
                        answer.putBoolean("capital", app.getCursorCapsMode(keyboard.getCurrentInputEditorInfo().inputType) != 0);
                    }
                    return null;
                });
                default -> throw new IllegalArgumentException(method);
            }
        } catch (Exception error) {
            throw new IllegalStateException(method + ": " + error, error);
        }
        return answer;
    }

    private static void onMain(Callable<Void> action) throws Exception {
        FutureTask<Void> task = new FutureTask<>(action);
        new Handler(Looper.getMainLooper()).post(task);
        task.get(10, TimeUnit.SECONDS);
    }

    @Override
    public boolean onCreate() {
        return true;
    }

    @Override
    public Cursor query(Uri uri, String[] columns, String where, String[] values, String order) {
        return null;
    }

    @Override
    public String getType(Uri uri) {
        return null;
    }

    @Override
    public Uri insert(Uri uri, ContentValues values) {
        return null;
    }

    @Override
    public int update(Uri uri, ContentValues values, String where, String[] args) {
        return 0;
    }

    @Override
    public int delete(Uri uri, String where, String[] args) {
        return 0;
    }
}
