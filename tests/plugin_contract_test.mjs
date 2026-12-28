import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile, stat } from 'node:fs/promises'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

import * as plugin from '../index.js'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')

test('exports a Cordis Host plugin that injects the skills registry', () => {
  assert.equal(typeof plugin.apply, 'function')
  assert.equal(plugin.name, 'pdf-reverser')
  assert.deepEqual(plugin.inject, ['skills'])
})

test('registers the bundled skill using the DSH 0.4 registration contract', async () => {
  const registered = []
  plugin.apply({
    skills: {
      register(skill) {
        registered.push(skill)
        return () => {}
      },
    },
  })

  assert.equal(registered.length, 1)
  const [skill] = registered
  assert.equal(skill.name, 'pdf-reverser')
  assert.ok(skill.description.length > 0)
  assert.ok(skill.whenToUse.length > 0)
  assert.equal(skill.source, 'bundled')
  assert.equal(skill.provider, 'pdf-reverser')
  assert.deepEqual(skill.invocation, { modelInvocable: true, userInvocable: true })
  assert.equal(skill.resourceBase.kind, 'directory')
  assert.match(skill.resourceBase.path, /\/skill$/)
  assert.ok(skill.content.length > 0 && !skill.content.startsWith('---'))

  const packageJson = JSON.parse(await readFile(join(root, 'package.json'), 'utf8'))
  assert.ok(skill.content.includes('（v' + packageJson.version + '）'))
  assert.equal((await stat(skill.path)).isFile(), true)
  assert.equal((await stat(join(skill.resourceBase.path, 'scripts', 'quality_gate.py'))).isFile(), true)
  assert.equal((await stat(join(skill.resourceBase.path, 'scripts', 'pdf_to_docx.py'))).isFile(), true)
  assert.match(skill.description, /PPTX/)
  assert.match(skill.description, /DOCX/)
})

test('manifest declares the verified DSH baseline and package metadata exports', async () => {
  const pkg = JSON.parse(await readFile(join(root, 'package.json'), 'utf8'))
  assert.equal(pkg.dsh.bundle.patch, './cordis.patch.yml')
  assert.equal(pkg.engines.dsh, '^0.4.0-rc.1')
  assert.equal(pkg.exports['./package.json'], './package.json')
  assert.equal(pkg.exports['./locale/*.json'], './locale/*.json')
  assert.equal(pkg.exports['./icon'], './icon.svg')
})
