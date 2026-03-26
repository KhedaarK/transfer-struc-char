/**
 * Trie data structure for efficient prefix and substring search
 */

class TrieNode {
  children: Map<string, TrieNode>;
  isEndOfWord: boolean;
  word: string | null;

  constructor() {
    this.children = new Map();
    this.isEndOfWord = false;
    this.word = null;
  }
}

export class Trie {
  private root: TrieNode;
  private allWords: string[];
  private substringIndex: Map<string, Set<string>>;

  constructor() {
    this.root = new TrieNode();
    this.allWords = [];
    this.substringIndex = new Map();
  }

  /**
   * Insert a word into the trie and substring index
   */
  insert(word: string): void {
    // Add to prefix trie
    let node = this.root;
    const lowerWord = word.toLowerCase();

    for (const char of lowerWord) {
      if (!node.children.has(char)) {
        node.children.set(char, new TrieNode());
      }
      node = node.children.get(char)!;
    }

    node.isEndOfWord = true;
    node.word = word;
    this.allWords.push(word);

    // Build substring index - index all substrings of length 1-4 for fast lookup
    for (let i = 0; i < lowerWord.length; i++) {
      for (let len = 1; len <= Math.min(4, lowerWord.length - i); len++) {
        const substring = lowerWord.substring(i, i + len);
        if (!this.substringIndex.has(substring)) {
          this.substringIndex.set(substring, new Set());
        }
        this.substringIndex.get(substring)!.add(word);
      }
    }
  }

  /**
   * Search for all words matching a prefix
   * Returns array of original words (preserving case)
   */
  searchPrefix(prefix: string): string[] {
    const results: string[] = [];
    let node = this.root;
    const lowerPrefix = prefix.toLowerCase();

    // Navigate to the prefix node
    for (const char of lowerPrefix) {
      if (!node.children.has(char)) {
        return results; // Prefix not found
      }
      node = node.children.get(char)!;
    }

    // Collect all words from this node
    this.collectWords(node, results);
    return results;
  }

  /**
   * Search for all words containing the substring anywhere
   * Returns array of original words (preserving case), sorted by relevance
   */
  search(query: string): string[] {
    if (!query.trim()) {
      return this.allWords;
    }

    const lowerQuery = query.toLowerCase();

    // First try prefix match (fastest)
    const prefixResults = this.searchPrefix(query);

    // Then get substring matches
    const substringMatches = new Set<string>();

    // Use the substring index for the first 4 chars
    const indexKey = lowerQuery.substring(0, Math.min(4, lowerQuery.length));
    const candidates = this.substringIndex.get(indexKey);

    if (candidates) {
      for (const word of candidates) {
        if (word.toLowerCase().includes(lowerQuery)) {
          substringMatches.add(word);
        }
      }
    } else {
      // Fall back to full scan if no index hit
      for (const word of this.allWords) {
        if (word.toLowerCase().includes(lowerQuery)) {
          substringMatches.add(word);
        }
      }
    }

    // Combine results: prefix matches first, then other substring matches
    const prefixSet = new Set(prefixResults);
    const results = [...prefixResults];

    for (const word of substringMatches) {
      if (!prefixSet.has(word)) {
        results.push(word);
      }
    }

    // Sort by relevance: exact match first, then by position of match, then alphabetically
    return results.sort((a, b) => {
      const aLower = a.toLowerCase();
      const bLower = b.toLowerCase();

      // Exact match gets highest priority
      if (aLower === lowerQuery) return -1;
      if (bLower === lowerQuery) return 1;

      // Starts with query gets second priority
      const aStartsWith = aLower.startsWith(lowerQuery);
      const bStartsWith = bLower.startsWith(lowerQuery);
      if (aStartsWith && !bStartsWith) return -1;
      if (!aStartsWith && bStartsWith) return 1;

      // Then by position of match
      const aIndex = aLower.indexOf(lowerQuery);
      const bIndex = bLower.indexOf(lowerQuery);
      if (aIndex !== bIndex) return aIndex - bIndex;

      // Finally alphabetical
      return aLower.localeCompare(bLower);
    });
  }

  /**
   * Recursively collect all words from a node
   */
  private collectWords(node: TrieNode, results: string[]): void {
    if (node.isEndOfWord && node.word) {
      results.push(node.word);
    }

    for (const child of node.children.values()) {
      this.collectWords(child, results);
    }
  }

  /**
   * Check if a word exists in the trie
   */
  has(word: string): boolean {
    let node = this.root;
    const lowerWord = word.toLowerCase();

    for (const char of lowerWord) {
      if (!node.children.has(char)) {
        return false;
      }
      node = node.children.get(char)!;
    }

    return node.isEndOfWord;
  }

  /**
   * Get all words in the trie
   */
  getAll(): string[] {
    return [...this.allWords];
  }

  /**
   * Create a Trie from an array of strings
   */
  static fromArray(words: string[]): Trie {
    const trie = new Trie();
    for (const word of words) {
      trie.insert(word);
    }
    return trie;
  }
}
