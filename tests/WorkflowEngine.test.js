const test = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const vm = require('node:vm');

// Load GAS files into a VM context to simulate the GAS environment
let graphCode = fs.readFileSync('src/Services/Workflow/WorkflowGraph.gs', 'utf8');
let engineCode = fs.readFileSync('src/Services/Workflow/WorkflowEngine.gs', 'utf8');

// Replace const with var so they become properties of the context object
graphCode = graphCode.replace('const WORKFLOW_GRAPH', 'var WORKFLOW_GRAPH');
engineCode = engineCode.replace('const WorkflowEngine', 'var WorkflowEngine');

const context = {
  console: {
    log: (...args) => console.log(...args),
    error: (...args) => console.error(...args),
    warn: (...args) => console.warn(...args),
  },
};

vm.createContext(context);
vm.runInContext(graphCode, context);
vm.runInContext(engineCode, context);

const WorkflowEngine = context.WorkflowEngine;

test('evaluateTransition - successful transition', () => {
  const result = WorkflowEngine.evaluateTransition('S01_RECEPCION', 'ADVANCE', {});
  assert.strictEqual(result.ok, true, 'Should be ok');
  assert.strictEqual(result.nextState, 'S02_VERIF_CATALOGO');
  assert.strictEqual(result.requiresReason, false);
});

test('evaluateTransition - transition requiring reason (missing reason)', () => {
  const result = WorkflowEngine.evaluateTransition('S02_VERIF_CATALOGO', 'REJECT', {});
  assert.strictEqual(result.ok, false, 'Should not be ok');
  assert.match(result.error, /requiere un motivo/);
});

test('evaluateTransition - transition requiring reason (with reason)', () => {
  const result = WorkflowEngine.evaluateTransition('S02_VERIF_CATALOGO', 'REJECT', {}, { reason: 'Test reason' });
  assert.strictEqual(result.ok, true, 'Should be ok');
  assert.strictEqual(result.nextState, 'S99_RECHAZADO');
  assert.strictEqual(result.requiresReason, true);
});

test('evaluateTransition - undefined transition', () => {
  const result = WorkflowEngine.evaluateTransition('S01_RECEPCION', 'UNKNOWN', {});
  assert.strictEqual(result.ok, false, 'Should not be ok');
  assert.match(result.error, /Transición no definida/);
});

test('evaluateTransition - guard fails', () => {
  // Push a custom transition to the graph for testing
  context.WORKFLOW_GRAPH.push({
    from: 'TEST_STATE',
    to: 'NEXT_STATE',
    event: 'TEST_EVENT',
    guard: () => false,
    requiresReason: false
  });

  const result = WorkflowEngine.evaluateTransition('TEST_STATE', 'TEST_EVENT', {});
  assert.strictEqual(result.ok, false, 'Should not be ok');
  assert.match(result.error, /No se cumplen las condiciones/);
});

test('evaluateTransition - guard throws error', () => {
  // Push a custom transition that throws to the graph for testing
  context.WORKFLOW_GRAPH.push({
    from: 'ERROR_STATE',
    to: 'NEXT_STATE',
    event: 'ERROR_EVENT',
    guard: () => { throw new Error('Guard crash'); },
    requiresReason: false
  });

  const result = WorkflowEngine.evaluateTransition('ERROR_STATE', 'ERROR_EVENT', {});
  assert.strictEqual(result.ok, false, 'Should not be ok');
  assert.match(result.error, /Error interno al evaluar/);
});
