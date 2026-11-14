import { statSync } from 'node:fs'
import { NodeIO } from '@gltf-transform/core'
import { ALL_EXTENSIONS } from '@gltf-transform/extensions'
import { meshopt } from '@gltf-transform/functions'
import { MeshoptEncoder } from 'meshoptimizer'

const file = process.argv[2] || 'src/asset/afei/afei-web.glb'
const output = process.argv[3] || file
await MeshoptEncoder.ready
const io = new NodeIO().registerExtensions(ALL_EXTENSIONS).registerDependencies({
  'meshopt.encoder': MeshoptEncoder,
})
const doc = await io.read(file)
await doc.transform(meshopt({ encoder: MeshoptEncoder, level: 'medium' }))
await io.write(output, doc)
console.log(`meshopt ${(statSync(output).size / 1024).toFixed(0)} KB`)
