import * as average from "./math/average";
import * as sum from "./math/sum";
import * as andFunction from "./logical/and";
import * as ifFunction from "./logical/if";
import * as notFunction from "./logical/not";
import * as orFunction from "./logical/or";
import * as concat from "./text/concat";
import * as now from "./volatile/now";
import * as sequence from "./dynamic/sequence";
import * as transpose from "./dynamic/transpose";
import type { SheetFunctionModule } from "./types";

const staticRegistry = new Map<string, SheetFunctionModule>(
  [sum, average, andFunction, ifFunction, notFunction, orFunction, concat, now, sequence, transpose].map((module) => [module.meta.name, module]),
);

export function getFunction(name: string): SheetFunctionModule | undefined {
  return staticRegistry.get(name.toUpperCase());
}

export function listFunctions(): SheetFunctionModule[] {
  return [...staticRegistry.values()];
}

export async function importFunction(name: string): Promise<SheetFunctionModule | undefined> {
  switch (name.toUpperCase()) {
    case "SUM":
      return import("./math/sum");
    case "AVERAGE":
      return import("./math/average");
    case "AND":
      return import("./logical/and");
    case "IF":
      return import("./logical/if");
    case "NOT":
      return import("./logical/not");
    case "OR":
      return import("./logical/or");
    case "CONCAT":
      return import("./text/concat");
    case "NOW":
      return import("./volatile/now");
    case "SEQUENCE":
      return import("./dynamic/sequence");
    case "TRANSPOSE":
      return import("./dynamic/transpose");
    default:
      return undefined;
  }
}
