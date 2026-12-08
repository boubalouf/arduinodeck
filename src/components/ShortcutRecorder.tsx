import { AlertTriangle, Keyboard } from 'lucide-react';
import { useEffect, useState } from 'react';
import { chordLabel } from '../../shared/keys';
import type { KeyChord, Modifier } from '../../shared/types';
import { keyFromEvent } from '../lib/keyCapture';

interface ShortcutRecorderProps {
  chord: KeyChord;
  platform: string;
  onChange: (chord: KeyChord) => void;
}

export function ShortcutRecorder({ chord, platform, onChange }: ShortcutRecorderProps) {
  const [recording, setRecording] = useState(false);
  const [hint, setHint] = useState<string | null>(null);
  const isMac = platform === 'darwin';

  useEffect(() => {
    if (!recording) return;

    const onKeyDown = (event: KeyboardEvent) => {
      event.preventDefault();
      event.stopPropagation();

      if (event.key === 'Escape') {
        setRecording(false);
        setHint(null);
        return;
      }

      const key = keyFromEvent(event);
      if (!key) return;

      const mods: Modifier[] = [];
      if (isMac ? event.metaKey : event.ctrlKey) mods.push('primary');
      if (isMac && event.ctrlKey) mods.push('ctrl');
      if (event.altKey) mods.push('alt');
      if (event.shiftKey) mods.push('shift');

      if (mods.length === 0) {
        setHint('Ajoutez au moins un modificateur (Ctrl/Cmd, Alt ou Maj).');
        return;
      }

      onChange({ mods, key });
      setHint(null);
      setRecording(false);
    };

    window.addEventListener('keydown', onKeyDown, true);
    return () => window.removeEventListener('keydown', onKeyDown, true);
  }, [recording, isMac, onChange]);

  return (
    <div className="shortcut-recorder">
      <button
        type="button"
        className={`recorder-field ${recording ? 'recording' : ''}`}
        onClick={() => setRecording((value) => !value)}
      >
        <Keyboard size={17} />
        <span>{recording ? 'Appuyez sur la combinaison…' : chordLabel(chord, platform)}</span>
        <span className="recorder-mode">{recording ? 'Échap pour annuler' : 'Enregistrer'}</span>
      </button>
      {hint && (
        <p className="field-error">
          <AlertTriangle size={14} />
          {hint}
        </p>
      )}
      <p className="field-hint">
        {isMac
          ? 'Ctrl devient automatiquement Cmd pour les raccourcis « principaux ».'
          : 'La touche « principale » correspond à Ctrl.'}
      </p>
    </div>
  );
}
