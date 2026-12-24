import { useEffect, useState } from 'react'

// Bunny loading screen: logo, then the bunny rises while you "breathe in",
// and once the notes are ready it fills the screen and fades into the app. Tap to skip once they're ready.
export default function Splash({ ready, onDone }) {
  const [step, setStep] = useState('logo') // logo -> breathe -> full -> fade -> gone
  const [risen, setRisen] = useState(false) // the rise has had time to play

  useEffect(() => {
    const a = setTimeout(() => setStep('breathe'), 450)
    const b = setTimeout(() => setRisen(true), 1300)
    return () => { clearTimeout(a); clearTimeout(b) }
  }, [])

  useEffect(() => {
    if (step === 'breathe' && ready && risen) setStep('full')
    if (step !== 'full' && step !== 'fade') return undefined
    const t = setTimeout(() => {
      if (step === 'full') setStep('fade')
      else { setStep('gone'); onDone() }
    }, step === 'full' ? 550 : 350)
    return () => clearTimeout(t)
  }, [step, ready, risen, onDone])

  if (step === 'gone') return null
  return (
    <div className={`splash ${step}`} role="status" aria-label="Opening your notes" onClick={() => { if (ready && step !== 'fade') setStep('fade') }}>
      <div className="splash-logo" aria-hidden="true">
        <svg viewBox="0 0 64 64" width="52" height="52">
          <g fill="#8fbfe3">
            <ellipse cx="22" cy="17" rx="7" ry="16" transform="rotate(-10 22 17)" />
            <ellipse cx="42" cy="17" rx="7" ry="16" transform="rotate(10 42 17)" />
            <circle cx="32" cy="42" r="20" />
          </g>
        </svg>
        <span>Word Space</span>
      </div>
      <p className="splash-text" aria-hidden="true">{step === 'full' || step === 'fade' ? 'Your page is ready' : 'Gathering your words…'}</p>
      <div className="splash-bunny" aria-hidden="true">
        <svg className="splash-ears" viewBox="0 0 220 150">
          <g transform="rotate(-12 70 150)">
            <ellipse cx="70" cy="85" rx="32" ry="82" fill="#8fbfe3" />
            <ellipse cx="70" cy="80" rx="15" ry="57" fill="#f4b6a6" />
          </g>
          <g transform="rotate(12 150 150)">
            <ellipse cx="150" cy="85" rx="32" ry="82" fill="#8fbfe3" />
            <ellipse cx="150" cy="80" rx="15" ry="57" fill="#f4b6a6" />
          </g>
        </svg>
        <div className="splash-dome" />
        <svg className="splash-face" viewBox="0 0 200 110">
          <ellipse cx="34" cy="55" rx="17" ry="10" fill="#f4b6a6" />
          <ellipse cx="166" cy="55" rx="17" ry="10" fill="#f4b6a6" />
          <g fill="none" stroke="#27415e" strokeWidth="6" strokeLinecap="round" strokeLinejoin="round">
            <path d="M52 28q12 14 24 0M124 28q12 14 24 0" />
            <path d="M100 62v10M76 72q12 16 24 0q12 16 24 0" />
          </g>
          <path d="M91 54q9-6 18 0q-3 8-9 9q-6-1-9-9z" fill="#27415e" />
        </svg>
      </div>
    </div>
  )
}
