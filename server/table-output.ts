export type TableOutput = 'cells' | 'excel-table';

// A bare “table” describes a layout. Only creation/conversion language in the
// current request opts into an Excel object; sheet contents and chat history cannot.
const objectName = /\b(?:(?:(?:excel|native|structured|actual|real)\s+)+tables?|table objects?|listobjects?)\b/;
const creation = /\b(?:create|make|build|generate|insert|add|give|want|need|as|into|use an?)\s+(?:(?:me|us|it|this|that|an?|the|new)\s+)*$/;
const conversion = /\b(?:convert|turn|format)\b[^,;.!?]*?\b(?:into|to|as)\s+(?:an?\s+)?(?:(?:excel|native|structured)\s+)*tables?\b/;
const shortcut = /(?:^\s*|\b(?:apply|use|press)\s+)(?:ctrl|control)\s*\+\s*t\b/;
const negative = /\b(?:no|not|never|without|avoid|skip|don't|dont|instead of|rather than)\b/;
const explanation = /\b(?:how (?:do|can|to)|what (?:is|does)|explain|instructions for|steps to)\b/;
const plainOutput = /(?:^\s*|\b(?:just|only|keep it as|keep them as|as|use)\s+)(?:an?\s+)?(?:plain|ordinary|regular|normal|simple)\s+(?:worksheet\s+)?(?:ranges?|cells?|rows?)\b/;

export function tableOutputFor(prompt: string): TableOutput {
  const text = prompt.toLowerCase().replaceAll('’', "'");
  let requested = false;
  for (const clause of text.split(/[,;.!?\n]|\bbut\b/)) {
    const plain = plainOutput.exec(clause);
    if (plain && !negative.test(clause.slice(0, plain.index))) return 'cells';
    const named = objectName.exec(clause);
    const instruction = conversion.exec(clause) ?? shortcut.exec(clause);
    const match = named ?? instruction;
    if (!match) continue;
    const before = clause.slice(0, match.index);
    if (negative.test(before)) return 'cells';
    if (!explanation.test(before) && (instruction || creation.test(before) || !before.trim())) requested = true;
  }
  return requested ? 'excel-table' : 'cells';
}
