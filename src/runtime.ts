/** Конец официальной поддержки Node.js 22 (nodejs/Release): с первого выпуска после этой даты нужен Node.js 24. */
const NODE_22_END = "30.04.2027";

/** Предупреждение о версии Node.js, которую коннектор скоро перестанет поддерживать; undefined — всё в порядке. */
export function runtimeNotice(version: string = process.versions.node): string | undefined {
  return Number(version.split(".")[0]) === 22
    ? `Node.js ${version}: поддержка Node.js 22 заканчивается ${NODE_22_END}, следующие версии коннектора потребуют ` +
        "Node.js 24. Поставьте актуальную LTS с nodejs.org."
    : undefined;
}
