import type { CallToolResult } from "@modelcontextprotocol/server";
import type { Connection } from "../context.js";

/**
 * Свойства инструмента, от которых зависит обёртка сервера: журнал, повтор, подсказки клиенту, страницы. Задаются в
 * конфиге самого инструмента (_meta: traits({…})) и клиенту не уходят. Раньше они лежали списками имён в server.ts, и
 * забытая строка давала не ошибку, а тихо неверное поведение. Теперь инструмент write.* без write в свойствах не
 * регистрируется: сервер не собирается, и это видит любой тест.
 */
export interface ToolTraits {
  /**
   * Как запись защищена от повтора:
   * create — создание: журнал удерживает исход, повтор не создаст второго объекта;
   * edit — значения пишутся целиком, повтор безопасен: журнал хранит только предпросмотр;
   * once — правка, которую нельзя повторять (добавить строку, провести с версией): журнал удерживает исход;
   * none — инструмент ничего не пишет.
   */
  write?: "create" | "edit" | "once" | "none";
  /** Перезаписывает или удаляет имеющееся в 1С: клиент спрашивает подтверждение (destructiveHint). */
  destructive?: boolean;
  /** Повтор тех же аргументов ничего не добавляет (idempotentHint). */
  idempotent?: boolean;
  /**
   * После создания есть ещё запись или сверка: повтор подтверждения идёт через инструмент, а не отвечает из журнала,
   * иначе второй шаг пропал бы молча. Функция — если шаг зависит от аргументов.
   */
  secondStep?: true | ((args: Record<string, unknown>) => boolean);
  /**
   * Дополнить ответ повтора, взятый из журнала. В отличие от secondStep, инструмент заново не собирает объект: данные в
   * 1С могли измениться, и сборка отказала бы «ничего не записано» по уже созданному.
   */
  onReplay?: (
    conn: Connection,
    result: CallToolResult,
    args: Record<string, unknown>,
  ) => Promise<CallToolResult>;
  /** Ответ повтора из журнала — квитанция, а не новое чтение документа из 1С. */
  receipt?: true;
  /** Отчёт по бухгалтерским проводкам: в КА 2 и ERP 2 к нему нужна приписка об отставании. */
  postings?: true;
  /** Список, который режется на страницы; countIsTotal — поле count считает все строки, а не страницу. */
  page?: { list: string; countIsTotal?: boolean };
  /** Как читать дальше срезанный вложенный список. */
  continuation?: string;
}

const TRAITS = Symbol("traits");

/** Значение для _meta конфига. Символьный ключ в JSON не попадает, поэтому наружу свойства не уходят. */
export const traits = (value: ToolTraits): Record<string, unknown> => ({ [TRAITS]: value });

/** Свойства из конфига инструмента; undefined — не заданы. */
export const traitsOf = (config: Record<string, unknown>): ToolTraits | undefined =>
  (config["_meta"] as { [TRAITS]?: ToolTraits } | undefined)?.[TRAITS];
