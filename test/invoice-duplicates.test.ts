import { describe, it, expect, vi, afterEach } from "vitest";
import { invoicesOnBasisNote } from "../src/odata/invoice-duplicates.js";
import { snapshotConnection, snapshotTools, SNAPSHOT_REF } from "./helpers/metadata-snapshot.js";
import type { Connection } from "../src/context.js";

const SALE = "5a1e0000-0000-4000-8000-000000000001";
const SF = "5f000000-0000-4000-8000-000000000002";
const SET = "Document_СчетФактураВыданный";

/** Ответы 1С: строки «Документы основания» и шапки найденных счетов-фактур. */
function answer(
  conn: Connection,
  rows: Array<Record<string, unknown>>,
  heads: Array<Record<string, unknown>>,
) {
  const paths: string[] = [];
  vi.spyOn(conn.client, "getCollection").mockImplementation(async (path: string) => {
    paths.push(decodeURIComponent(path));
    return { value: path.startsWith(`${SET}_ДокументыОснования`) ? rows : path.startsWith(SET) ? heads : [] };
  });
  return paths;
}

describe("invoicesOnBasisNote — счёт-фактура на это основание уже есть", () => {
  afterEach(() => vi.restoreAllMocks());

  it("называет номер, дату и ref существующего счёта-фактуры", async () => {
    const conn = snapshotConnection();
    const paths = answer(
      conn,
      [{ Ref_Key: SF }],
      [{ Ref_Key: SF, Number: "0000-000012 ", Date: "2026-12-01T10:00:00", Posted: true }],
    );
    const note = await invoicesOnBasisNote(conn, SET, "Document_РеализацияТоваровУслуг", SALE);
    expect(note).toContain("№ 0000-000012 от 01.12.2026");
    expect(note).toContain(SF);
    expect(note).not.toContain("не проведён");
    // Основание — составное поле: только через cast, иначе 1С отвечает «Нельзя сравнивать поля…».
    expect(paths[0]).toContain(`ДокументОснование eq cast(guid'${SALE}', 'Document_РеализацияТоваровУслуг')`);
    expect(paths[1]).toContain("DeletionMark eq false");
  });

  it("непроведённый тоже показывает — и отмечает это", async () => {
    const conn = snapshotConnection();
    answer(
      conn,
      [{ Ref_Key: SF }],
      [{ Ref_Key: SF, Number: "12", Date: "2026-12-01T00:00:00", Posted: false }],
    );
    expect(await invoicesOnBasisNote(conn, SET, "Document_РеализацияТоваровУслуг", SALE)).toContain(
      "не проведён",
    );
  });

  it("помеченный на удаление не считается: шапки не нашлось — предупреждения нет", async () => {
    const conn = snapshotConnection();
    answer(conn, [{ Ref_Key: SF }], []);
    expect(await invoicesOnBasisNote(conn, SET, "Document_РеализацияТоваровУслуг", SALE)).toBeUndefined();
  });

  it("основание не встречается — второго запроса нет", async () => {
    const conn = snapshotConnection();
    const paths = answer(conn, [], []);
    expect(await invoicesOnBasisNote(conn, SET, "Document_РеализацияТоваровУслуг", SALE)).toBeUndefined();
    expect(paths).toHaveLength(1);
  });

  it("таблица «Документы основания» не опубликована — без проверки и без запросов", async () => {
    const conn = snapshotConnection();
    vi.spyOn(conn, "available").mockResolvedValue(new Set([SET]));
    const paths = answer(conn, [{ Ref_Key: SF }], [{ Ref_Key: SF }]);
    expect(await invoicesOnBasisNote(conn, SET, "Document_РеализацияТоваровУслуг", SALE)).toBeUndefined();
    expect(paths).toHaveLength(0);
  });
});

describe("create_issued_invoice в Бухгалтерии: предупреждение о дубле в предпросмотре", () => {
  afterEach(() => vi.restoreAllMocks());

  it("второй счёт-фактура на ту же реализацию — предпросмотр предупреждает", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    answer(
      conn,
      [{ Ref_Key: SF }],
      [{ Ref_Key: SF, Number: "0000-000012", Date: "2026-12-01T00:00:00", Posted: true }],
    );
    const r = await snapshotTools(conn)["write.sales.create_issued_invoice"]!.handler(
      { baseDocumentRef: SNAPSHOT_REF, confirm: false },
      {},
    );
    expect(r.isError, JSON.stringify(r.content)).toBeFalsy();
    expect(JSON.stringify(r.structuredContent)).toContain("уже есть счёт-фактура: № 0000-000012");
  });

  it("первого счёта-фактуры нет — предупреждения нет", async () => {
    const conn = snapshotConnection({ ODATA_WRITABLE: "true" });
    answer(conn, [], []);
    const r = await snapshotTools(conn)["write.sales.create_issued_invoice"]!.handler(
      { baseDocumentRef: SNAPSHOT_REF, confirm: false },
      {},
    );
    expect(r.isError, JSON.stringify(r.content)).toBeFalsy();
    expect(JSON.stringify(r.structuredContent)).not.toContain("уже есть счёт-фактура");
  });
});
