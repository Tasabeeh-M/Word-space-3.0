// Inside the Android / iOS app, the browser's download, print, pop-up and share features do nothing,
// so these hand the job to the phone instead.
import { Capacitor } from '@capacitor/core'
import { Directory, Encoding, Filesystem } from '@capacitor/filesystem'
import { Share } from '@capacitor/share'
import { Printer } from '@capgo/capacitor-printer'

export const isNative = Capacitor.isNativePlatform()

const cancelled = (err) => /cancel/i.test(err?.message || '')

export async function shareText(title, text) {
  try { await Share.share({ title, text }) }
  catch (err) { if (!cancelled(err)) throw err }
}

// Write the file to the app's cache, then open the share sheet so it can be saved or sent
export async function shareFile(filename, data) {
  const path = filename.replace(/[\\/:*?"<>|#%]+/g, '-')
  const { uri } = await Filesystem.writeFile({ path, data, directory: Directory.Cache, encoding: Encoding.UTF8 })
  try { await Share.share({ title: path, files: [uri] }) }
  catch (err) { if (!cancelled(err)) throw err }
}

// Opens the system print screen, which includes "Save as PDF"
export const printHtml = (name, html) => Printer.printHtml({ name, html })

// Saves a PDF (base64) straight into the phone's Documents/WordSpace folder.
// If the phone won't allow that, falls back to the share sheet so it can still be saved.
export async function savePdf(filename, base64) {
  const name = filename.replace(/[\\/:*?"<>|#%]+/g, '-')
  try {
    await Filesystem.writeFile({ path: `WordSpace/${name}`, data: base64, directory: Directory.Documents, recursive: true })
    return { saved: true, where: `Documents/WordSpace/${name}` }
  } catch {
    const { uri } = await Filesystem.writeFile({ path: name, data: base64, directory: Directory.Cache })
    try { await Share.share({ title: name, files: [uri] }) }
    catch (err) { if (!cancelled(err)) throw err }
    return { saved: false }
  }
}
