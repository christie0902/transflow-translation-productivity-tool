/**
 * Tag protection logic for translation.
 * Replaces tags with placeholders like [[TAG_1]] to prevent them from being translated.
 */

const TAG_REGEX = /(\{[0-9]+\}|<[^>]+>|\[#[^\]]+\]|%[a-zA-Z]|\{\{[^}]+\}\})/g;

export interface ProtectedText {
  original: string;
  protected: string;
  tags: string[];
}

export function protectTags(text: string): ProtectedText {
  const tags: string[] = [];
  const protectedText = text.replace(TAG_REGEX, (match) => {
    const index = tags.length;
    tags.push(match);
    return `[[TAG_${index}]]`;
  });

  return {
    original: text,
    protected: protectedText,
    tags,
  };
}

export function restoreTags(protectedText: string, tags: string[]): string {
  let restored = protectedText;
  tags.forEach((tag, index) => {
    const placeholder = `[[TAG_${index}]]`;
    // Use split/join to replace all occurrences if needed, though usually tags are unique placeholders
    restored = restored.split(placeholder).join(tag);
  });
  return restored;
}
