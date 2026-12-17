/*
 * Testes em JavaScript real das funções puras extraídas do dashboard.
 * Executar com Node (quando disponível):
 *   node tests/test_meta_estoque.js
 *
 * As funções são lidas diretamente do HTML — não há cópia da lógica aqui.
 */
'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const html = fs.readFileSync(
  path.join(__dirname, '..', 'dashboard', 'Dashboard_Giro_NewParts.html'),
  'utf8'
);

function extract(html, startMarker, endMarker) {
  const a = html.indexOf(startMarker);
  const b = html.indexOf(endMarker);
  assert.ok(a >= 0 && b > a, `Marcadores não encontrados: ${startMarker}`);
  return html.slice(a + startMarker.length, b);
}

const FIXED_NOW = Date.parse('2026-12-15T12:00:00Z');
class FakeDate extends Date {
  static now() { return FIXED_NOW; }
}

function loadFns(source) {
  const ctx = { Number, Math, Date: FakeDate, console };
  vm.createContext(ctx);
  vm.runInContext(`const DIAS_MES=30;\n${source}\nthis.excessoFinanceiro=excessoFinanceiro;this.classificarEstoque=classificarEstoque;this.ddeItem=ddeItem;`, ctx);
  return ctx;
}

const ctx = loadFns(
  extract(html, '/* EXCESSO_FINANCEIRO:INICIO */', '/* EXCESSO_FINANCEIRO:FIM */') +
  '\n' +
  extract(html, '/* DDE_ITEM:INICIO */', '/* DDE_ITEM:FIM */') +
  '\n' +
  extract(html, '/* CLASSIFICAR_ESTOQUE:INICIO */', '/* CLASSIFICAR_ESTOQUE:FIM */')
);
const { classificarEstoque, excessoFinanceiro, ddeItem } = ctx;

const dia = (n) => new Date(FIXED_NOW - n * 86400000).toISOString().slice(0, 10);
const cls = (args) => classificarEstoque({ estoqueFinanceiro: 100, ultimaVenda: null, ...args });

let passed = 0;
function check(name, fn) {
  try { fn(); passed++; console.log(`ok - ${name}`); }
  catch (err) { console.error(`NOT OK - ${name}\n  ${err.message}`); process.exitCode = 1; }
}

// --- Classificação: 10 rótulos e ordem de prioridade -----------------------
check('P1 meta inválida (ausente, zero, negativa, texto)', () => {
  for (const meta of [undefined, null, '', 0, -1, 'abc', NaN, Infinity]) {
    assert.equal(cls({ dde: 180, metaEstoque: meta }), 'Meta de estoque inválida');
  }
});
check('P2 estoque financeiro nulo', () => {
  assert.equal(classificarEstoque({ dde: 180, estoqueFinanceiro: null, ultimaVenda: null, metaEstoque: 120 }), 'Sem dados de estoque');
  assert.equal(classificarEstoque({ dde: 180, estoqueFinanceiro: undefined, ultimaVenda: null, metaEstoque: 120 }), 'Sem dados de estoque');
});
check('P3 sem estoque', () => {
  for (const v of [0, -10, '0']) assert.equal(cls({ dde: 180, estoqueFinanceiro: v, metaEstoque: 120 }), 'Sem estoque');
});
check('P4 DDE negativo', () => {
  assert.equal(cls({ dde: -5, metaEstoque: 120 }), 'DDE inválido - verificar');
});
check('P5/P6 DDE preenchido ignora última venda', () => {
  assert.equal(cls({ dde: 180, ultimaVenda: dia(10), metaEstoque: 120 }), 'Excesso acima da meta');
  assert.equal(cls({ dde: 120, ultimaVenda: dia(5), metaEstoque: 120 }), 'Dentro da meta');
  assert.equal(cls({ dde: 90, ultimaVenda: dia(300), metaEstoque: 120 }), 'Dentro da meta');
  assert.equal(cls({ dde: 0, ultimaVenda: dia(300), metaEstoque: 120 }), 'Dentro da meta');
});
check('P7 DDE em branco sem última venda', () => {
  for (const v of [undefined, null, '', 0, false]) {
    assert.equal(cls({ dde: null, ultimaVenda: v, metaEstoque: 120 }), 'Sem histórico de vendas');
  }
});
check('P8 data de última venda no futuro', () => {
  assert.equal(cls({ dde: null, ultimaVenda: dia(-3), metaEstoque: 120 }), 'Data de última venda inválida');
});
check('P9 estoque sem giro', () => {
  assert.equal(cls({ dde: null, ultimaVenda: dia(200), metaEstoque: 120 }), 'Estoque sem giro');
});
check('P10 investigar DDE — venda recente', () => {
  assert.equal(cls({ dde: null, ultimaVenda: dia(120), metaEstoque: 120 }), 'Investigar DDE - venda recente');
  assert.equal(cls({ dde: null, ultimaVenda: dia(30), metaEstoque: 120 }), 'Investigar DDE - venda recente');
});
check('Meta dinâmica altera a classificação', () => {
  assert.equal(cls({ dde: 90, metaEstoque: 120 }), 'Dentro da meta');
  assert.equal(cls({ dde: 90, metaEstoque: 60 }), 'Excesso acima da meta');
});

// --- Excesso financeiro: _R$ Estoque Disp − (meta × R$ CMV / 30) ------------
const brl = (n) => n.toFixed(2).replace('.', ',');
const CENARIOS = [
  [200.00, 30.00, [[120, '80,00'], [90, '110,00'], [60, '140,00']]],
  [103.22, 8.2267, [[120, '70,31'], [90, '78,54'], [60, '86,77']]],
  [103.22, 0, [[120, '103,22'], [60, '103,22']]],
  [10.00, 30.00, [[120, '0,00'], [60, '0,00']]],
];
check('Nova fórmula — estoque, CMV mensal e meta configurável', () => {
  for (const [estoque, cmv, casos] of CENARIOS) {
    for (const [meta, esperado] of casos) {
      const valor = excessoFinanceiro({
        estoqueFinanceiro: estoque,
        cmvMensal: cmv,
        metaEstoque: meta,
      });
      assert.equal(brl(valor), esperado, `estoque=${estoque} cmv=${cmv} meta=${meta}`);
    }
  }
});
check('Excesso é zero quando o estoque cabe na meta (ou é nulo/negativo)', () => {
  const args = { estoqueFinanceiro: 103.22, cmvMensal: 8.2267, metaEstoque: 120 };
  assert.equal(excessoFinanceiro({ ...args, metaEstoque: 400 }), 0);
  assert.equal(excessoFinanceiro({ ...args, estoqueFinanceiro: 0 }), 0);
  assert.equal(excessoFinanceiro({ ...args, estoqueFinanceiro: -1 }), 0);
});
check('Sem CMV — saldo integral em excesso', () => {
  assert.equal(excessoFinanceiro({ estoqueFinanceiro: 103.22, cmvMensal: 0, metaEstoque: 120 }), 103.22);
});
check('Meta inválida não retorna zero "válido"', () => {
  for (const meta of [undefined, null, '', 0, -1, 'abc', NaN, Infinity]) {
    assert.equal(
      excessoFinanceiro({ estoqueFinanceiro: 103.22, cmvMensal: 8.2267, metaEstoque: meta }),
      null
    );
  }
});

// --- DDE unificado: _R$ Estoque Disp / R$ CMV × 30 -------------------------
check('DDE = estoque / CMV mensal × 30', () => {
  const dias = ddeItem({ estoqueRS: 24.68, cmvMensal: 8.2267 });
  assert.ok(Math.abs(dias - 90) < 0.001, `esperado ~90, obtido ${dias}`);
  assert.equal(ddeItem({ estoqueRS: 200, cmvMensal: 30 }), 200);
});
check('Sem CMV o DDE fica em branco; estoque zerado dá 0 dias', () => {
  assert.equal(ddeItem({ estoqueRS: 103.22, cmvMensal: 0 }), null);
  assert.equal(ddeItem({ estoqueRS: 0, cmvMensal: 30 }), 0);
});

console.log(`\n${passed} verificações concluídas.`);
