import { useEffect, useState } from 'react';
import type { OsdPayload } from '../../shared/types';
import { api } from '../lib/api';

export function Osd() {
  const [payload, setPayload] = useState<OsdPayload | null>(null);
  const [seq, setSeq] = useState(0);

  useEffect(() => {
    const off = api.onOsd((next) => {
      setPayload(next);
      setSeq((value) => value + 1);
    });
    return off;
  }, []);

  return (
    <div className="osd-root">
      {payload && (
        <div key={seq} className={`osd-card tone-${payload.tone ?? 'default'}`}>
          <span className="osd-icon">{payload.icon}</span>
          <div className="osd-text">
            <span className="osd-title">{payload.title}</span>
            {payload.subtitle && <span className="osd-subtitle">{payload.subtitle}</span>}
            {typeof payload.progress === 'number' && (
              <span className="osd-progress">
                <i style={{ width: `${Math.round(Math.max(0, Math.min(1, payload.progress)) * 100)}%` }} />
              </span>
            )}
          </div>
        </div>
      )}
    </div>
  );
}
