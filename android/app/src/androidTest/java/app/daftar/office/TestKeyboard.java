package app.daftar.office;

import android.graphics.Color;
import android.inputmethodservice.InputMethodService;
import android.view.KeyEvent;
import android.view.View;
import android.view.inputmethod.EditorInfo;
import android.view.inputmethod.InputConnection;
import org.json.JSONArray;
import org.json.JSONException;

/** A keyboard without keys, as high as others are. The tests say what it sends to the app. */
public class TestKeyboard extends InputMethodService {
    static volatile TestKeyboard current;

    @Override
    public void onCreate() {
        super.onCreate();
        current = this;
    }

    @Override
    public void onDestroy() {
        current = null;
        super.onDestroy();
    }

    @Override
    public View onCreateInputView() {
        int height = (int) (260 * getResources().getDisplayMetrics().density);
        View keys = new View(this) {
            @Override
            protected void onMeasure(int width, int ignored) {
                setMeasuredDimension(MeasureSpec.getSize(width), height);
            }
        };
        keys.setBackgroundColor(Color.DKGRAY);
        return keys;
    }

    @Override
    public boolean onEvaluateFullscreenMode() {
        return false;
    }

    @Override
    public boolean onEvaluateInputViewShown() { // also when the emulator has real keys
        super.onEvaluateInputViewShown();
        return true;
    }

    /** @param step its name and what goes with it, for example ["compose", "नम"] */
    void send(JSONArray step) throws JSONException {
        InputConnection app = getCurrentInputConnection();
        switch (step.getString(0)) {
            case "compose" -> app.setComposingText(step.getString(1), 1); // the word that is being typed
            case "commit" -> app.commitText(step.getString(1), 1);
            case "finish" -> app.finishComposingText();
            case "delete" -> app.deleteSurroundingText(step.getInt(1), step.getInt(2)); // signs before and after the caret
            case "retake" -> { // the last signs are being typed again, so many
                int caret = app.getTextBeforeCursor(10_000, 0).length();
                app.setComposingRegion(caret - step.getInt(1), caret);
            }
            case "move" -> { // the caret, by so many signs: a finger slides on the space bar
                int caret = app.getTextBeforeCursor(10_000, 0).length() + step.getInt(1);
                app.setSelection(caret, caret);
            }
            case "backspace" -> sendDownUpKeyEvents(KeyEvent.KEYCODE_DEL);
            case "enter" -> sendDownUpKeyEvents(KeyEvent.KEYCODE_ENTER);
            case "done" -> app.performEditorAction(EditorInfo.IME_ACTION_DONE); // the key that ends a field
            case "left" -> sendDownUpKeyEvents(KeyEvent.KEYCODE_DPAD_LEFT);
            default -> throw new IllegalArgumentException(step.toString());
        }
    }
}
