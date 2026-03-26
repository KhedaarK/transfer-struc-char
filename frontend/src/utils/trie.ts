/**
 * Trie data structure for efficient prefix-based search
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

  constructor() {
    this.root = new TrieNode();
  }

  /**
   * Insert a word into the trie
   */
  insert(word: string): void {
    let node = this.root;
    const lowerWord = word.toLowerCase();

    for (const char of lowerWord) {
      if (!node.children.has(char)) {
        node.children.set(char, new TrieNode());
      }
      node = node.children.get(char)!;
    }

    node.isEndOfWord = true;
    node.word = word; // Store original case
  }

  /**
   * Search for all words matching a prefix
   * Returns array of original words (preserving case)
   */
  search(prefix: string): string[] {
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
