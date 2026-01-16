const { validateCitation, formatCitation, citationPatterns } = require('../src/taskpane.js');

describe('Citation Validation', () => {
  describe('validateCitation', () => {
    test('should validate correct APA citation', () => {
      const citation = '(Smith, 2024)';
      const issues = validateCitation(citation, 'apa');
      expect(issues).toHaveLength(0);
    });

    test('should detect missing parentheses', () => {
      const citation = 'Smith, 2024';
      const issues = validateCitation(citation, 'apa');
      expect(issues).toHaveLength(1);
      expect(issues[0].title).toBe('Malformed Citation');
    });

    test('should detect missing year in APA citation', () => {
      const citation = '(Smith)';
      const issues = validateCitation(citation, 'apa');
      expect(issues.some(issue => issue.title === 'Missing Year')).toBe(true);
    });

    test('should detect missing author in APA citation', () => {
      const citation = '(2024)';
      const issues = validateCitation(citation, 'apa');
      expect(issues.some(issue => issue.title === 'Missing Author')).toBe(true);
    });

    test('should validate multiple authors in APA citation', () => {
      const citation = '(Smith, Jones, & Brown, 2024)';
      const issues = validateCitation(citation, 'apa');
      expect(issues).toHaveLength(0);
    });

    test('should validate APA citation with page numbers', () => {
      const citation = '(Smith, 2024, p. 123)';
      const issues = validateCitation(citation, 'apa');
      expect(issues).toHaveLength(0);
    });
  });

  describe('formatCitation', () => {
    test('should format APA citation correctly', () => {
      const data = {
        author: 'Smith',
        year: '2024',
        title: 'Test Article',
        journal: 'Test Journal'
      };
      const formatted = formatCitation(data, 'apa');
      expect(formatted).toBe('(Smith, 2024)');
    });

    test('should format MLA citation correctly', () => {
      const data = {
        author: 'Smith',
        year: '2024',
        title: 'Test Article'
      };
      const formatted = formatCitation(data, 'mla');
      expect(formatted).toBe('(Smith)');
    });

    test('should format Chicago citation correctly', () => {
      const data = {
        author: 'Smith',
        year: '2024',
        title: 'Test Article'
      };
      const formatted = formatCitation(data, 'chicago');
      expect(formatted).toBe('(Smith 2024)');
    });

    test('should default to APA format for unknown style', () => {
      const data = {
        author: 'Smith',
        year: '2024'
      };
      const formatted = formatCitation(data, 'unknown');
      expect(formatted).toBe('(Smith, 2024)');
    });
  });

  describe('citationPatterns', () => {
    test('APA pattern should match valid citations', () => {
      const text = 'This is a test (Smith, 2024) with citation.';
      const matches = text.match(citationPatterns.apa.inText);
      expect(matches).toHaveLength(1);
      expect(matches[0]).toBe('(Smith, 2024)');
    });

    test('APA pattern should match citations with page numbers', () => {
      const text = 'Quote here (Smith, 2024, p. 123).';
      const matches = text.match(citationPatterns.apa.inText);
      expect(matches).toHaveLength(1);
      expect(matches[0]).toBe('(Smith, 2024, p. 123)');
    });

    test('APA pattern should match multiple authors', () => {
      const text = 'Research shows (Smith, Jones, & Brown, 2024) that...';
      const matches = text.match(citationPatterns.apa.inText);
      expect(matches).toHaveLength(1);
      expect(matches[0]).toBe('(Smith, Jones, & Brown, 2024)');
    });

    test('MLA pattern should match author-only citations', () => {
      const text = 'According to research (Smith 45).';
      const matches = text.match(citationPatterns.mla.inText);
      expect(matches).toHaveLength(1);
      expect(matches[0]).toBe('(Smith 45)');
    });

    test('should not match malformed citations', () => {
      const text = 'This is not a citation Smith, 2024 without parentheses.';
      const matches = text.match(citationPatterns.apa.inText);
      expect(matches).toBeNull();
    });
  });
});

describe('Citation Processing', () => {
  test('should handle empty citation text', () => {
    const issues = validateCitation('', 'apa');
    expect(issues.length).toBeGreaterThan(0);
  });

  test('should handle null citation text', () => {
    const issues = validateCitation(null, 'apa');
    expect(issues.length).toBeGreaterThan(0);
  });

  test('should handle undefined style', () => {
    const citation = '(Smith, 2024)';
    const issues = validateCitation(citation, undefined);
    expect(Array.isArray(issues)).toBe(true);
  });

  test('should format citation with missing data', () => {
    const data = {
      author: 'Smith'
      // Missing year
    };
    const formatted = formatCitation(data, 'apa');
    expect(formatted).toContain('Smith');
  });
});

describe('Pattern Matching Edge Cases', () => {
  test('should handle citations with special characters', () => {
    const text = 'Citation with special chars (O\'Brien, 2024).';
    const matches = text.match(citationPatterns.apa.inText);
    expect(matches).toHaveLength(1);
  });

  test('should handle citations with numbers in author names', () => {
    const text = 'Corporate author (Company123, 2024).';
    const matches = text.match(citationPatterns.apa.inText);
    expect(matches).toHaveLength(1);
  });

  test('should handle multiple citations in one text', () => {
    const text = 'Multiple citations (Smith, 2024) and (Jones, 2023) here.';
    const matches = text.match(citationPatterns.apa.inText);
    expect(matches).toHaveLength(2);
  });

  test('should handle citations with et al.', () => {
    const text = 'Citation with et al. (Smith et al., 2024).';
    const matches = text.match(citationPatterns.apa.inText);
    expect(matches).toHaveLength(1);
  });
});
