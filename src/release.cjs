#!/usr/bin/env node
const fs = require('node:fs')
const {parseArgs, promisify} = require('node:util')
const exec = promisify(require('node:child_process').exec)

const { values, positionals } = parseArgs({
  options: {help: {
      type: 'boolean',
      short: 'h',
      default: false,
    },
  },
  allowPositionals: true,
})

const usage = () => {
    console.log("Usage: ./release.cjs [patch|minor|major]")
    console.log(
`   Bumps the version in package.json, creates a tag,
   and updates the version string added to the config sheet`)
    process.exit(0)
}

if (values.help) usage()

const versionChangeType = positionals[0]
if (!['patch', 'minor', 'major'].includes(versionChangeType)) {
    console.error(`ERROR: unrecognized version type "${versionChangeType}"`)
    usage()
}

async function main() {
    // 1) Update version in package.json
    const pkg = JSON.parse(fs.readFileSync("package.json"))
    const versionArray = pkg.version.split(".").map(v => parseInt(v, 10))
    const versionInfo = {
        fullVersion: pkg.version,
        major: versionArray[0],
        minor: versionArray[1],
        patch: versionArray[2],
    }
    versionInfo[versionChangeType] += 1
    versionInfo.fullVersion = `${versionInfo.major}.${versionInfo.minor}.${versionInfo.patch}`
    console.log(`New version: ${versionInfo.fullVersion}`)
    pkg.version = versionInfo.fullVersion

    try {
        fs.writeFileSync("package.json", JSON.stringify(pkg, null, 2))
    } catch (e) {
        console.error('Error writing new version to package.json', e)
        process.exit(1)
    }

    // 2) Update version in app.js
    const appJsPath = "src/app.js"
    try {
        const appJs = fs.readFileSync(appJsPath, { encoding: 'utf-8' })
        fs.writeFileSync(appJsPath, appJs.replace(/const APP_VERSION += +.*\n/, `const APP_VERSION = "${versionInfo.fullVersion}"\n`))
    } catch (e) {
        console.error(`Error writing new version to ${appJsPath}`)
        console.error(e)
        process.exit(1)
    }

    // 3) Git add and commit, create a tag
    await exec(`git add package.json ${appJsPath}`)
    let { stdout, stderr } = await exec(`git commit -S -m "release: v${versionInfo.fullVersion}"`)
    if (stderr) {
        console.error(`Error running git commit`)
        console.error(stderr)
        process.exit(1)
    }
    if (stdout) console.log(stdout);

    ({ stdout, stderr } = await exec(`git tag v${versionInfo.fullVersion}`))
    if (stderr) {
        console.error(`Error adding git tag "v${versionInfo.fullVersion}":`)
        console.error(stderr)
        process.exit(1)
    }
    if (stdout) console.log(stdout)

    console.log('Success')
}

main()
