// Jest setup file for Office Add-in testing

// Create mock elements function
const createMockElement = () => ({
  onclick: null,
  addEventListener: jest.fn(),
  click: jest.fn(),
  setAttribute: jest.fn(),
  getAttribute: jest.fn(),
  style: {}
});

// Mock document.getElementById before any imports
const originalGetElementById = document.getElementById;
document.getElementById = jest.fn((id) => {
  // Return mock elements for Office Add-in UI elements
  if (id.includes('-') || id === 'scan-citations' || id === 'scan-references' || 
      id === 'apply-style' || id === 'add-citation' || id === 'insert-bibliography' ||
      id === 'format-all' || id === 'close-modal' || id === 'cancel-citation' ||
      id === 'insert-citation' || id === 'add-citation-modal') {
    return createMockElement();
  }
  return originalGetElementById.call(document, id);
});
global.Office = {
  onReady: jest.fn((callback) => {
    if (typeof callback === 'function') {
      callback({ host: 'Word' });
    }
    return Promise.resolve({ host: 'Word' });
  }),
  context: {
    document: {},
    mailbox: {}
  },
  actions: {
    associate: jest.fn()
  },
  addin: {
    showAsTaskpane: jest.fn()
  },
  HostApplication: {
    Word: 'Word',
    Excel: 'Excel',
    PowerPoint: 'PowerPoint'
  }
};

global.Word = {
  run: jest.fn((callback) => {
    const mockContext = {
      document: {
        body: {
          text: 'Sample document text with (Author, 2024) citation.',
          search: jest.fn(() => ({
            items: []
          })),
          insertText: jest.fn(),
          clear: jest.fn()
        },
        getSelection: jest.fn(() => ({
          insertText: jest.fn(),
          getRange: jest.fn(() => ({
            select: jest.fn()
          }))
        }))
      },
      load: jest.fn(),
      sync: jest.fn(() => Promise.resolve())
    };
    
    return Promise.resolve(callback(mockContext));
  }),
  InsertLocation: {
    replace: 'Replace',
    start: 'Start',
    end: 'End'
  }
};

// Mock localStorage
const localStorageMock = {
  getItem: jest.fn(),
  setItem: jest.fn(),
  removeItem: jest.fn(),
  clear: jest.fn()
};
global.localStorage = localStorageMock;

// Mock sessionStorage
const sessionStorageMock = {
  getItem: jest.fn(),
  setItem: jest.fn(),
  removeItem: jest.fn(),
  clear: jest.fn()
};
global.sessionStorage = sessionStorageMock;



// Reset all mocks before each test
beforeEach(() => {
  jest.clearAllMocks();
});
