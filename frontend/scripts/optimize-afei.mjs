// Rebuilds src/asset/afei/afei-web.glb from the original Mixamo glb.
// One-off tools, not app dependencies:
// npm install --no-save @gltf-transform/core@4.2.1 @gltf-transform/functions@4.2.1 @gltf-transform/extensions@4.2.1 meshoptimizer@0.22.0 sharp@0.34.4
import { spawnSync } from 'node:child_process'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { NodeIO } from '@gltf-transform/core'
import { ALL_EXTENSIONS, EXTTextureWebP } from '@gltf-transform/extensions'
import sharp from 'sharp'

const input = 'src/asset/afei/Meshy_AI_ChubbyManRigged_20261114_animated_mixamo_All_animation.glb'
const output = 'src/asset/afei/afei-web.glb'
const scratch = mkdtempSync(join(tmpdir(), 'afei-web-'))
const staged = join(scratch, 'afei-web.glb')

const io = new NodeIO().registerExtensions(ALL_EXTENSIONS)
const doc = await io.read(input)

const kept = []
for (const material of doc.getRoot().listMaterials()) {
  const base = material.getBaseColorTexture()
  const normal = material.getNormalTexture()
  if (base && !kept.includes(base)) kept.push(base)
  if (normal && !kept.includes(normal)) kept.push(normal)
  material.setMetallicFactor(0)
  material.setRoughnessFactor(0.92)
  material.setMetallicRoughnessTexture(null)
}

doc.createExtension(EXTTextureWebP).setRequired(true)
for (const texture of kept) {
  const source = Buffer.from(texture.getImage())
  const quality = texture.getName() === 'normal' ? 88 : 78
  const encoded = await sharp(source).resize(1024, 1024).webp({ quality }).toBuffer()
  texture.setImage(encoded)
  texture.setMimeType('image/webp')
  console.log(`${texture.getName()} ${(encoded.byteLength / 1024).toFixed(0)} KB`)
}

for (const texture of doc.getRoot().listTextures()) {
  if (!kept.includes(texture)) texture.dispose()
}

for (const animation of doc.getRoot().listAnimations()) {
  for (const channel of animation.listChannels()) {
    const node = channel.getTargetNode()
    if (!node || channel.getTargetPath() !== 'translation' || !/hips/i.test(node.getName())) continue
    const rest = node.getTranslation()
    const locked = channel.getSampler().getOutput().getArray().slice()
    for (let index = 0; index < locked.length; index += 3) {
      locked[index] = rest[0]
      locked[index + 2] = rest[2]
    }
    channel.getSampler().getOutput().setArray(locked)
  }
}

await io.write(staged, doc)
const packed = spawnSync(process.execPath, ['scripts/meshopt-afei.mjs', staged, output], { stdio: 'inherit' })
rmSync(scratch, { recursive: true, force: true })
if (packed.status !== 0) process.exit(packed.status ?? 1)
