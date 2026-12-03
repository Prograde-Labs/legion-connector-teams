export function resolveReplyHint(
  template: string | null,
  botName: string,
): string | undefined {
  if (template === null) return undefined;
  const hint = template.replaceAll('{bot}', botName).trim();
  return hint || undefined;
}
