import { AsyncLocalStorage } from "node:async_hooks";

/**
 * Версия объекта, с которой сверяется правка (expectedDataVersion), на время одного вызова. Кладёт её обёртка сервера,
 * читает patchOrPreview — общий конец всех путей правки, поэтому параметр не протаскивается через каждый из них.
 *
 * Сверка — чтением перед PATCH, а не заголовком If-Match: 1С принимает PATCH с чужой версией (живые БП 3.0, КА 2.6 и
 * Розница 3.0, 28.12.2026). Между чтением и записью остаётся короткое окно, атомарности нет.
 */
const store = new AsyncLocalStorage<{ expected: string | undefined }>();

export const withVersionCheck = <T>(expected: string | undefined, fn: () => Promise<T>): Promise<T> =>
  store.run({ expected }, fn);

/** undefined — инструмент версию не сверяет. */
export const versionCheck = (): { expected: string | undefined } | undefined => store.getStore();
