import { run as realRun, type Run } from "./run.js";

/** Окна ввода. Только macOS: в Windows и Linux окно на живой машине не проверено, там пароль вводят командой login. */
export interface Dialogs {
  /** undefined — отменили, не ответили или окно показать нельзя (сеанс без экрана). */
  password(text: string): Promise<string | undefined>;
  /** Номер нажатой кнопки; undefined — закрыли или не ответили. */
  choose(text: string, buttons: readonly string[]): Promise<number | undefined>;
}

const TITLE = "1c-odata-mcp";
/** Окно без ответа закрывается само: брошенное не должно висеть на экране сутками. */
const GIVE_UP_S = 300;

// Тексты передаются аргументами, а не вставкой в код AppleScript: кавычка в адресе или логине не станет командой.
const PASSWORD_SCRIPT = `on run argv
set r to display dialog (item 1 of argv) with title "${TITLE}" default answer "" with hidden answer buttons {"Отмена", "Подключиться"} default button 2 cancel button 1 giving up after ${GIVE_UP_S}
if gave up of r then error number -128
return text returned of r
end run`;
// Кнопки — сначала в переменную: `count of rest of argv` прямо в команде macOS 27 отвечает «кнопка не существует» (-50).
const CHOOSE_SCRIPT = `on run argv
set b to rest of argv
set r to display dialog (item 1 of argv) with title "${TITLE}" buttons b default button (count of b) giving up after ${GIVE_UP_S}
if gave up of r then error number -128
return button returned of r
end run`;

export function systemDialogs(platform = process.platform, run: Run = realRun): Dialogs | undefined {
  if (platform !== "darwin") return undefined;
  const show = async (script: string, args: readonly string[]) => {
    const r = await run("/usr/bin/osascript", ["-e", script, ...args], {
      timeoutMs: (GIVE_UP_S + 10) * 1000,
    });
    // osascript добавляет ровно один перевод строки; пробелы в начале и конце пароля — часть пароля.
    return r.code === 0 ? r.stdout.replace(/\r?\n$/, "") : undefined;
  };
  return {
    password: async (text) => (await show(PASSWORD_SCRIPT, [text])) || undefined,
    choose: async (text, buttons) => {
      const answer = await show(CHOOSE_SCRIPT, [text, ...buttons]);
      const at = answer === undefined ? -1 : buttons.indexOf(answer);
      return at < 0 ? undefined : at;
    },
  };
}
