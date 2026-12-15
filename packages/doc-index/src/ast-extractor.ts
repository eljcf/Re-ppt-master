import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join } from 'node:path';
import type ts from 'typescript';
import {
  GENERATED_API_ENTRIES,
  GENERATED_ENUM_ENTRIES,
} from './generated-catalog.js';
import type {
  ApiDocCategory,
  ApiSymbolDocEntry,
  EnumCatalogEntry,
} from './types.js';

type TypeScriptApi = typeof ts;

let cachedTs: TypeScriptApi | undefined;

/**
 * Lazily loads `typescript` only during build-time extraction or freshness verification tests,
 * keeping runtime `new OfflineDocIndex().search(...)` completely free of compiler load overhead.
 */
function loadTypeScript(): TypeScriptApi {
  if (!cachedTs) {
    const req = createRequire(import.meta.url);
    cachedTs = req('typescript') as TypeScriptApi;
  }
  return cachedTs;
}

export interface ExtractedScriptApiCatalog {
  readonly enums: readonly EnumCatalogEntry[];
  readonly apis: readonly ApiSymbolDocEntry[];
}

export interface CatalogFreshnessResult {
  readonly fresh: boolean;
  readonly diffSummary?: string;
}

interface TargetClassSpec {
  readonly className: string;
  readonly symbolPrefix: string;
  readonly defaultCategory: ApiDocCategory;
  readonly defaultVia: string;
  readonly orderRank: number;
  readonly genericSubstitutions?: Readonly<Record<string, string>>;
}

const TARGET_CLASS_SPECS: Readonly<Record<string, TargetClassSpec>> = {
  Presentation: {
    className: 'Presentation',
    symbolPrefix: 'Presentation',
    defaultCategory: 'presentation',
    defaultVia: 'SlidesApp.getActivePresentation()',
    orderRank: 1,
  },
  Slide: {
    className: 'Slide',
    symbolPrefix: 'Slide',
    defaultCategory: 'slide',
    defaultVia: 'SlidesApp.getActivePresentation().getSlides()[index]',
    orderRank: 2,
  },
  PageElement: {
    className: 'PageElement',
    symbolPrefix: 'PageElement',
    defaultCategory: 'shape',
    defaultVia: 'slide.getPageElementById(id)',
    orderRank: 3,
  },
  Shape: {
    className: 'Shape',
    symbolPrefix: 'Shape',
    defaultCategory: 'shape',
    defaultVia: 'slide.getPageElementById(id).asShape()',
    orderRank: 4,
  },
  Image: {
    className: 'Image',
    symbolPrefix: 'Image',
    defaultCategory: 'image',
    defaultVia: 'slide.getPageElementById(id).asImage()',
    orderRank: 5,
  },
  Line: {
    className: 'Line',
    symbolPrefix: 'Line',
    defaultCategory: 'line',
    defaultVia: 'slide.getLines()[i]',
    orderRank: 6,
  },
  Table: {
    className: 'Table',
    symbolPrefix: 'Table',
    defaultCategory: 'table',
    defaultVia: 'slide.getTables()[i]',
    orderRank: 7,
  },
  TableCell: {
    className: 'TableCell',
    symbolPrefix: 'TableCell',
    defaultCategory: 'table',
    defaultVia: 'table.getCell(row, col)',
    orderRank: 8,
  },
  TableRow: {
    className: 'TableRow',
    symbolPrefix: 'TableRow',
    defaultCategory: 'table',
    defaultVia: 'table.getRow(rowIndex)',
    orderRank: 9,
  },
  TableColumn: {
    className: 'TableColumn',
    symbolPrefix: 'TableColumn',
    defaultCategory: 'table',
    defaultVia: 'table.getColumn(columnIndex)',
    orderRank: 10,
  },
  Group: {
    className: 'Group',
    symbolPrefix: 'Group',
    defaultCategory: 'shape',
    defaultVia: 'slide.getGroups()[i]',
    orderRank: 11,
  },
  TextRange: {
    className: 'TextRange',
    symbolPrefix: 'TextRange',
    defaultCategory: 'text',
    defaultVia: 'shape.getText()',
    orderRank: 12,
  },
  TextStyle: {
    className: 'TextStyle',
    symbolPrefix: 'TextStyle',
    defaultCategory: 'text',
    defaultVia: 'shape.getText().getTextStyle()',
    orderRank: 13,
  },
  ParagraphStyle: {
    className: 'ParagraphStyle',
    symbolPrefix: 'ParagraphStyle',
    defaultCategory: 'text',
    defaultVia: 'shape.getText().getParagraphStyle()',
    orderRank: 14,
  },
  ListStyle: {
    className: 'ListStyle',
    symbolPrefix: 'ListStyle',
    defaultCategory: 'text',
    defaultVia: 'shape.getText().getListStyle()',
    orderRank: 15,
  },
  Border: {
    className: 'Border',
    symbolPrefix: 'Border',
    defaultCategory: 'shape',
    defaultVia: 'shape.getBorder()',
    orderRank: 16,
  },
  SolidFill: {
    className: 'SolidFill',
    symbolPrefix: 'SolidFill',
    defaultCategory: 'shape',
    defaultVia: 'shape.getFill()',
    orderRank: 17,
  },
  PageBackground: {
    className: 'PageBackground',
    symbolPrefix: 'PageBackground',
    defaultCategory: 'slide',
    defaultVia: 'slide.getBackground()',
    orderRank: 18,
  },
  NotesPage: {
    className: 'NotesPage',
    symbolPrefix: 'NotesPage',
    defaultCategory: 'slide',
    defaultVia: 'slide.getNotesPage()',
    orderRank: 19,
  },
  DeckBuilderNamespace: {
    className: 'DeckBuilderNamespace',
    symbolPrefix: 'DeckBuilder',
    defaultCategory: 'extension',
    defaultVia: 'DeckBuilder',
    orderRank: 20,
    genericSubstitutions: {
      TSlide: 'Slide',
      TShape: 'Shape',
      TElement: 'PageElement',
    },
  },
  DeckBuildSession: {
    className: 'DeckBuildSession',
    symbolPrefix: 'DeckBuildSession',
    defaultCategory: 'extension',
    defaultVia: 'DeckBuilder.fromActive()',
    orderRank: 21,
    genericSubstitutions: {
      TSlide: 'Slide',
      TShape: 'Shape',
      TElement: 'PageElement',
    },
  },
  TemplateRegistryNamespace: {
    className: 'TemplateRegistryNamespace',
    symbolPrefix: 'TemplateRegistry',
    defaultCategory: 'extension',
    defaultVia: 'TemplateRegistry',
    orderRank: 22,
  },
};

const VALID_CATEGORIES = new Set<ApiDocCategory>([
  'presentation',
  'slide',
  'shape',
  'text',
  'image',
  'line',
  'table',
  'extension',
]);

function hasModifier(
  tsApi: TypeScriptApi,
  node: ts.Node,
  kind: ts.SyntaxKind,
): boolean {
  if (!tsApi.canHaveModifiers(node)) {
    return false;
  }
  const modifiers = tsApi.getModifiers(node);
  return Boolean(modifiers?.some((m) => m.kind === kind));
}

function collapseWhitespace(input: string): string {
  return input.replace(/\s+/g, ' ').trim();
}

function splitCamelToWords(identifier: string): string {
  return identifier
    .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
    .replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2')
    .toLowerCase();
}

function applyTypeSubstitutions(
  rawTypeText: string,
  substitutions?: Readonly<Record<string, string>>,
): string {
  let cleaned = collapseWhitespace(rawTypeText)
    .replace(/\{\s+/g, '{ ')
    .replace(/\s+\}/g, ' }')
    .replace(/;\s+\}/g, ' }');

  if (substitutions) {
    cleaned = cleaned.replace(/<TSlide,\s*TShape,\s*TElement>/g, '');
    for (const [genericName, concreteName] of Object.entries(substitutions)) {
      const pattern = new RegExp(`\\b${genericName}\\b`, 'g');
      cleaned = cleaned.replace(pattern, concreteName);
    }
  }
  return cleaned;
}

function inferTypeFromInitializer(
  tsApi: TypeScriptApi,
  initializer: ts.Expression,
  sf: ts.SourceFile,
): string {
  if (
    tsApi.isNumericLiteral(initializer) ||
    (tsApi.isPrefixUnaryExpression(initializer) &&
      tsApi.isNumericLiteral(initializer.operand))
  ) {
    return 'number';
  }
  if (
    initializer.kind === tsApi.SyntaxKind.TrueKeyword ||
    initializer.kind === tsApi.SyntaxKind.FalseKeyword
  ) {
    return 'boolean';
  }
  if (
    tsApi.isStringLiteral(initializer) ||
    tsApi.isNoSubstitutionTemplateLiteral(initializer)
  ) {
    return 'string';
  }
  const raw = initializer.getText(sf);
  if (/getPage(Width|Height)\(\)/.test(raw)) {
    return 'number';
  }
  return 'unknown';
}

function extractConstEnumsFromPort(
  tsApi: TypeScriptApi,
  portSourceFile: ts.SourceFile,
): {
  readonly enums: readonly EnumCatalogEntry[];
  readonly enumByTypeAlias: ReadonlyMap<string, EnumCatalogEntry>;
} {
  const rawEnumValues = new Map<string, string[]>();
  const aliasByEnumName = new Map<string, string>();

  for (const stmt of portSourceFile.statements) {
    if (
      tsApi.isVariableStatement(stmt) &&
      hasModifier(tsApi, stmt, tsApi.SyntaxKind.ExportKeyword)
    ) {
      for (const decl of stmt.declarationList.declarations) {
        if (!tsApi.isIdentifier(decl.name) || !decl.initializer) {
          continue;
        }
        let expr: ts.Expression = decl.initializer;
        let isConstAssertion = false;
        if (tsApi.isAsExpression(expr) && expr.type.getText(portSourceFile) === 'const') {
          isConstAssertion = true;
          expr = expr.expression;
        }
        if (!isConstAssertion || !tsApi.isObjectLiteralExpression(expr)) {
          continue;
        }
        const values: string[] = [];
        for (const prop of expr.properties) {
          if (tsApi.isPropertyAssignment(prop)) {
            if (tsApi.isStringLiteral(prop.initializer)) {
              values.push(prop.initializer.text);
            } else if (tsApi.isIdentifier(prop.name) || tsApi.isStringLiteral(prop.name)) {
              values.push(prop.name.text);
            }
          }
        }
        if (values.length > 0) {
          rawEnumValues.set(decl.name.text, values);
        }
      }
    } else if (
      tsApi.isTypeAliasDeclaration(stmt) &&
      hasModifier(tsApi, stmt, tsApi.SyntaxKind.ExportKeyword)
    ) {
      const aliasName = stmt.name.text;
      if (tsApi.isIndexedAccessTypeNode(stmt.type)) {
        const objTypeText = stmt.type.objectType.getText(portSourceFile);
        const match = /typeof\s+([A-Za-z0-9_]+)/.exec(objTypeText);
        if (match?.[1] && !aliasByEnumName.has(match[1])) {
          aliasByEnumName.set(match[1], aliasName);
        }
      }
    }
  }

  const enums: EnumCatalogEntry[] = [];
  const enumByTypeAlias = new Map<string, EnumCatalogEntry>();

  for (const [enumName, values] of rawEnumValues.entries()) {
    const typeAliasName = aliasByEnumName.get(enumName) ?? `${enumName}Name`;
    const entry: EnumCatalogEntry = {
      enumName,
      typeAliasName,
      qualifiedName: `SlidesApp.${enumName}`,
      values,
    };
    enums.push(entry);
    enumByTypeAlias.set(typeAliasName, entry);
  }

  return { enums, enumByTypeAlias };
}

interface ParsedMethodJsDoc {
  readonly isInternal: boolean;
  readonly summary?: string;
  readonly category?: ApiDocCategory;
  readonly via?: string;
  readonly pitfall?: string;
  readonly keywords: readonly string[];
}

function parseMethodJsDoc(
  tsApi: TypeScriptApi,
  method: ts.MethodDeclaration,
): ParsedMethodJsDoc {
  const jsDocs = (method as unknown as { jsDoc?: readonly ts.JSDoc[] }).jsDoc ?? [];
  let isInternal = false;
  let summary: string | undefined;
  let category: ApiDocCategory | undefined;
  let via: string | undefined;
  let pitfall: string | undefined;
  const keywords: string[] = [];

  for (const doc of jsDocs) {
    const commentText = tsApi.getTextOfJSDocComment(doc.comment);
    if (commentText) {
      const cleaned = collapseWhitespace(commentText);
      if (cleaned.length > 0) {
        summary = cleaned;
      }
    }
    for (const tag of doc.tags ?? []) {
      const tagName = tag.tagName.text;
      const rawTagText = collapseWhitespace(
        tsApi.getTextOfJSDocComment(tag.comment) ?? '',
      );
      if (tagName === 'internal') {
        isInternal = true;
      } else if (tagName === 'category' && VALID_CATEGORIES.has(rawTagText as ApiDocCategory)) {
        category = rawTagText as ApiDocCategory;
      } else if (tagName === 'via' && rawTagText.length > 0) {
        via = rawTagText;
      } else if (tagName === 'pitfall' && rawTagText.length > 0) {
        pitfall = rawTagText;
      } else if (tagName === 'keywords' && rawTagText.length > 0) {
        for (const token of rawTagText.split(/[\s,，]+/)) {
          const trimmed = token.trim();
          if (trimmed.length > 0 && !keywords.includes(trimmed)) {
            keywords.push(trimmed);
          }
        }
      }
    }
  }

  return {
    isInternal,
    ...(summary !== undefined ? { summary } : {}),
    ...(category !== undefined ? { category } : {}),
    ...(via !== undefined ? { via } : {}),
    ...(pitfall !== undefined ? { pitfall } : {}),
    keywords,
  };
}

function formatMethodSignatureAndEnumHint(
  tsApi: TypeScriptApi,
  method: ts.MethodDeclaration,
  methodName: string,
  spec: TargetClassSpec,
  sf: ts.SourceFile,
  enumByTypeAlias: ReadonlyMap<string, EnumCatalogEntry>,
): { readonly signature: string; readonly enumHint?: string } {
  const referencedAliases: string[] = [];
  const collectTypeRefs = (typeNode: ts.TypeNode | undefined): void => {
    if (!typeNode) return;
    const visit = (node: ts.Node): void => {
      if (tsApi.isTypeReferenceNode(node)) {
        const refName = node.typeName.getText(sf);
        if (enumByTypeAlias.has(refName) && !referencedAliases.includes(refName)) {
          referencedAliases.push(refName);
        }
      }
      tsApi.forEachChild(node, visit);
    };
    visit(typeNode);
  };

  const paramStrings: string[] = [];
  for (const param of method.parameters) {
    const paramName = param.name.getText(sf);
    const isRest = Boolean(param.dotDotDotToken);
    const isOptional = !isRest && Boolean(param.questionToken || param.initializer);
    collectTypeRefs(param.type);

    const paramType = param.type
      ? applyTypeSubstitutions(param.type.getText(sf), spec.genericSubstitutions)
      : param.initializer
        ? inferTypeFromInitializer(tsApi, param.initializer, sf)
        : 'unknown';

    const prefix = isRest ? '...' : '';
    const optMark = isOptional ? '?' : '';
    paramStrings.push(`${prefix}${paramName}${optMark}: ${paramType}`);
  }

  collectTypeRefs(method.type);
  const returnType = method.type
    ? applyTypeSubstitutions(method.type.getText(sf), spec.genericSubstitutions)
    : 'void';

  const signature = `${methodName}(${paramStrings.join(', ')}): ${returnType}`;

  const primaryAlias = referencedAliases[0];
  const enumEntry = primaryAlias ? enumByTypeAlias.get(primaryAlias) : undefined;
  const enumHint = enumEntry
    ? `${enumEntry.typeAliasName} (${enumEntry.qualifiedName}): ${enumEntry.values.join(' | ')}`
    : undefined;

  return {
    signature,
    ...(enumHint !== undefined ? { enumHint } : {}),
  };
}

function extractClassMethodsFromSource(
  tsApi: TypeScriptApi,
  sf: ts.SourceFile,
  enumByTypeAlias: ReadonlyMap<string, EnumCatalogEntry>,
): Array<{ readonly orderRank: number; readonly entry: ApiSymbolDocEntry }> {
  const extracted: Array<{ readonly orderRank: number; readonly entry: ApiSymbolDocEntry }> = [];

  for (const stmt of sf.statements) {
    if (!tsApi.isClassDeclaration(stmt) || !stmt.name) {
      continue;
    }
    const spec = TARGET_CLASS_SPECS[stmt.name.text];
    if (!spec) {
      continue;
    }

    for (const member of stmt.members) {
      if (!tsApi.isMethodDeclaration(member)) {
        continue;
      }
      if (
        hasModifier(tsApi, member, tsApi.SyntaxKind.PrivateKeyword) ||
        hasModifier(tsApi, member, tsApi.SyntaxKind.ProtectedKeyword) ||
        hasModifier(tsApi, member, tsApi.SyntaxKind.StaticKeyword)
      ) {
        continue;
      }
      if (!tsApi.isIdentifier(member.name)) {
        continue;
      }
      const methodName = member.name.text;
      if (methodName.startsWith('_')) {
        continue;
      }

      const jsDoc = parseMethodJsDoc(tsApi, member);
      if (jsDoc.isInternal) {
        continue;
      }

      const symbol = `${spec.symbolPrefix}.${methodName}`;
      const { signature, enumHint } = formatMethodSignatureAndEnumHint(
        tsApi,
        member,
        methodName,
        spec,
        sf,
        enumByTypeAlias,
      );

      const defaultKeywords = [
        symbol,
        splitCamelToWords(methodName),
      ].filter((k, idx, arr) => k.length > 0 && arr.indexOf(k) === idx);

      const keywords = jsDoc.keywords.length > 0 ? jsDoc.keywords : defaultKeywords;

      const entry: ApiSymbolDocEntry = {
        kind: 'api',
        symbol,
        category: jsDoc.category ?? spec.defaultCategory,
        via: jsDoc.via ?? spec.defaultVia,
        signature,
        ...(jsDoc.summary !== undefined ? { summary: jsDoc.summary } : {}),
        ...(enumHint !== undefined ? { enumHint } : {}),
        ...(jsDoc.pitfall !== undefined ? { pitfall: jsDoc.pitfall } : {}),
        keywords,
      };

      extracted.push({ orderRank: spec.orderRank, entry });
    }
  }

  return extracted;
}

/**
 * Parses `port.ts`, `models.ts`, and `extensions.ts` under `scriptApiSrcDir` using
 * TypeScript Compiler API (`ts.createSourceFile`) and extracts all exported `as const` enums
 * and public `Slide Script` API method contracts in deterministic order.
 */
export function extractApiCatalogFromScriptApiSource(
  scriptApiSrcDir: string,
): ExtractedScriptApiCatalog {
  const tsApi = loadTypeScript();

  const portPath = join(scriptApiSrcDir, 'port.ts');
  const modelsPath = join(scriptApiSrcDir, 'models.ts');
  const extensionsPath = join(scriptApiSrcDir, 'extensions.ts');

  const portSf = tsApi.createSourceFile(
    'port.ts',
    readFileSync(portPath, 'utf8'),
    tsApi.ScriptTarget.ES2022,
    true,
  );
  const modelsSf = tsApi.createSourceFile(
    'models.ts',
    readFileSync(modelsPath, 'utf8'),
    tsApi.ScriptTarget.ES2022,
    true,
  );
  const extensionsSf = tsApi.createSourceFile(
    'extensions.ts',
    readFileSync(extensionsPath, 'utf8'),
    tsApi.ScriptTarget.ES2022,
    true,
  );

  const { enums, enumByTypeAlias } = extractConstEnumsFromPort(tsApi, portSf);
  const rawMethods = [
    ...extractClassMethodsFromSource(tsApi, modelsSf, enumByTypeAlias),
    ...extractClassMethodsFromSource(tsApi, extensionsSf, enumByTypeAlias),
  ];

  // Deterministic ordering by class hierarchy rank, preserving declaration order within each class.
  const indexed = rawMethods.map((item, idx) => ({ ...item, declIndex: idx }));
  indexed.sort((a, b) => a.orderRank - b.orderRank || a.declIndex - b.declIndex);

  return {
    enums,
    apis: indexed.map((item) => item.entry),
  };
}

/**
 * Renders a deterministic TypeScript source module (`generated-catalog.ts`) from an extracted AST catalog.
 */
export function renderGeneratedCatalogModule(catalog: ExtractedScriptApiCatalog): string {
  const header = [
    '// AUTO-GENERATED FROM packages/script-api/src BY ast-extractor.ts — DO NOT EDIT MANUALLY.',
    "import type { ApiSymbolDocEntry, EnumCatalogEntry } from './types.js';",
    '',
  ].join('\n');

  const enumsJson = JSON.stringify(catalog.enums, null, 2);
  const apisJson = JSON.stringify(catalog.apis, null, 2);

  return `${header}export const GENERATED_ENUM_ENTRIES: readonly EnumCatalogEntry[] = ${enumsJson};\n\nexport const GENERATED_API_ENTRIES: readonly ApiSymbolDocEntry[] = ${apisJson};\n`;
}

/**
 * Verifies 100% single-source-of-truth freshness between live `packages/script-api/src` AST
 * and the committed static `generated-catalog.ts` module.
 */
export function verifyCatalogFreshness(scriptApiSrcDir: string): CatalogFreshnessResult {
  const live = extractApiCatalogFromScriptApiSource(scriptApiSrcDir);
  const diffs: string[] = [];

  const liveEnumMap = new Map(live.enums.map((e) => [e.enumName, e]));
  const genEnumMap = new Map(GENERATED_ENUM_ENTRIES.map((e) => [e.enumName, e]));

  for (const [name, liveEnum] of liveEnumMap.entries()) {
    const genEnum = genEnumMap.get(name);
    if (!genEnum) {
      diffs.push(`Missing enum in generated-catalog: ${name}`);
    } else if (JSON.stringify(liveEnum) !== JSON.stringify(genEnum)) {
      diffs.push(`Stale enum definition for ${name}`);
    }
  }
  for (const name of genEnumMap.keys()) {
    if (!liveEnumMap.has(name)) {
      diffs.push(`Removed enum still present in generated-catalog: ${name}`);
    }
  }

  const liveApiMap = new Map(live.apis.map((a) => [a.symbol, a]));
  const genApiMap = new Map(GENERATED_API_ENTRIES.map((a) => [a.symbol, a]));

  for (const [symbol, liveApi] of liveApiMap.entries()) {
    const genApi = genApiMap.get(symbol);
    if (!genApi) {
      diffs.push(`Missing API method in generated-catalog: ${symbol}`);
    } else if (JSON.stringify(liveApi) !== JSON.stringify(genApi)) {
      diffs.push(
        `Stale API entry for ${symbol} (live sig="${liveApi.signature}" vs generated sig="${genApi.signature}")`,
      );
    }
  }
  for (const symbol of genApiMap.keys()) {
    if (!liveApiMap.has(symbol)) {
      diffs.push(`Removed API method still present in generated-catalog: ${symbol}`);
    }
  }

  if (diffs.length === 0 && JSON.stringify(live.apis) !== JSON.stringify(GENERATED_API_ENTRIES)) {
    diffs.push('API catalog entry ordering differs from deterministic AST extraction order');
  }

  if (diffs.length > 0) {
    return {
      fresh: false,
      diffSummary: diffs.slice(0, 15).join('; '),
    };
  }
  return { fresh: true };
}
