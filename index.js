import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

export const name = 'pdf-pptx-reverser'
export const inject = ['skills']

const skillDir = join(dirname(fileURLToPath(import.meta.url)), 'skill')
const skillFile = join(skillDir, 'SKILL.md')

function parseSkill(raw) {
  const m = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/.exec(raw)
  if (!m) throw new Error('pdf-pptx-reverser: SKILL.md has no YAML frontmatter')
  const fm = m[1]
  const field = (key) => {
    const r = new RegExp('^' + key + ':\\s*(.+)$', 'm').exec(fm)
    return r ? r[1].trim() : undefined
  }
  const name = field('name')
  const description = field('description')
  if (name !== 'pdf-pptx-reverser') throw new Error('pdf-pptx-reverser: unexpected skill name in SKILL.md')
  if (!description) throw new Error('pdf-pptx-reverser: SKILL.md has no description')
  return { name, description, whenToUse: field('whenToUse'), content: raw.slice(m[0].length).trim() }
}

export function apply(ctx) {
  const skill = parseSkill(readFileSync(skillFile, 'utf8'))
  ctx.skills.register({
    name: skill.name,
    description: skill.description,
    whenToUse: skill.whenToUse,
    source: 'bundled',
    provider: 'pdf-pptx-reverser',
    path: skillFile,
    resourceBase: { kind: 'directory', path: skillDir.replaceAll('\\', '/') },
    content: skill.content,
    invocation: { modelInvocable: true, userInvocable: true },
  })
}
