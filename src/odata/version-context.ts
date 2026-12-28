import { AsyncLocalStorage } from "node:async_hooks";

/**
 * Версия объекта, с которой сверяется правка (expectedDataVersion), на время одного вызова. Кладёт её обёртка сервера,
 * читает patchOrPreview — общий конец всех путей правки, поэтому параметр не протаскивается через каждый из них.
 *
 * Сверка — чтением перед PATCH, а не заголовком If-Match: 1С принимает PATCH с чужой версией (живые БП 3.0, КА 2.6 и
 * Розница 3.0, 28.12.2026). Между чтением и записью остаётся короткое окно, атомарности нет.
 */
interface EditCall {
  expected: string | undefined;
  /** Запись ушла в 1С и окончательно не отклонена: данные могли измениться. Ставит клиент OData. */
  reached: boolean;
}
const store = new AsyncLocalStorage<EditCall>();

export const withVersionCheck = <T>(
  expected: string | undefined,
  fn: (call: EditCall) => Promise<T>,
): Promise<T> => {
  const call: EditCall = { expected, reached: false };
  return store.run(call, () => fn(call));
};

/** undefined — инструмент версию не сверяет. */
export const versionCheck = (): EditCall | undefined => store.getStore();
