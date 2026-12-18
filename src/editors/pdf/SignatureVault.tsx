import { useEffect, useState } from 'react';
import { appleScan } from '../../platform/photoOcr';
import { t } from '../../i18n';

interface Props {
  image: () => string | null;
  enabled: boolean;
  allowed: () => boolean;
  insert: (data: string) => void;
}

function signatureNames(data: unknown): string[] {
  if (!Array.isArray(data) || data.length > 8 || data.some(name => typeof name !== 'string' || !name || name.length > 40)) {
    throw Error(t('키체인의 서명 목록을 읽지 못했습니다.', 'Could not read the signature list from Keychain.'));
  }
  return data;
}

export function SignatureVault({image, enabled, allowed, insert}: Props) {
  const [names, setNames] = useState<string[]>([]);
  const [name, setName] = useState('');
  const [remove, setRemove] = useState('');
  const [busy, setBusy] = useState(true);
  const [message, setMessage] = useState('');
  useEffect(() => {
    let active = true;
    void appleScan<string[]>('list').then(items => {
      if (active) setNames(signatureNames(items));
    }).catch(e => { if (active) setMessage(e.message); })
      .finally(() => { if (active) setBusy(false); });
    return () => { active = false; };
  }, []);

  async function run(action: 'save' | 'remove' | 'load', key: string) {
    if (busy || !allowed()) return;
    setBusy(true);
    setMessage('');
    try {
      if (action === 'load') {
        const data = await appleScan<string>('load', key);
        if (typeof data !== 'string' || data.length > 256 * 1024 || !/^data:image\/(png|jpeg);base64,/.test(data))
          throw Error(t('서명 이미지를 읽지 못했습니다.', 'Could not read the signature image.'));
        insert(data);
      } else {
        const payload = action === 'save' ? image() : '';
        if (payload === null) return;
        setNames(signatureNames(await appleScan<string[]>(action, key, payload)));
        setRemove('');
        setName('');
        setMessage(action === 'save' ? t('키체인에 보관했습니다.', 'Saved to Keychain.') : t('보관함에서 삭제했습니다.', 'Deleted from Keychain.'));
      }
    } catch (e) {
      setMessage((e as Error).message);
    } finally {
      setBusy(false);
    }
  }
  return <fieldset disabled={busy} className="space-y-2 border-t border-[var(--border)] pt-3 text-xs">
    <legend>{t('이 기기의 서명 보관함', 'Signatures on this device')}</legend>
    <p>{t('저장을 누르면 이름과 이미지를 이 기기의 키체인에만 보관합니다. 문서에 삽입한 이미지는 PDF와 복구본에도 남습니다.',
      'Save stores the name and image in this device’s Keychain. Inserted images remain in PDFs and recovery copies.')}</p>
    <div className="flex gap-2">
      <input className="min-w-0 flex-1 border rounded px-2 bg-transparent" placeholder={t('서명 이름', 'Signature name')}
        aria-label={t('서명 이름', 'Signature name')} maxLength={40} value={name} onChange={e=>setName(e.target.value)} />
      <button type="button" className="toolbar-btn disabled:opacity-40" disabled={!enabled || !name.trim()}
        onClick={()=>void run('save',name.trim())}>{t('키체인에 저장', 'Save to Keychain')}</button>
    </div>
    {names.map(key => <div key={key} className="flex items-center gap-2">
      <span className="flex-1 truncate">{key}</span>
      {remove === key ?
        <><button type="button" className="toolbar-btn" onClick={()=>setRemove('')}>{t('취소','Cancel')}</button>
          <button type="button" className="toolbar-btn text-red-600" onClick={()=>void run('remove',key)}>{t('삭제 확인','Confirm deletion')}</button></> :
        <><button type="button" className="toolbar-btn" onClick={()=>void run('load',key)}>{t('삽입','Insert')}</button>
          <button type="button" className="toolbar-btn" onClick={()=>setRemove(key)}>{t('삭제','Delete')}</button></>}
    </div>)}
    {message && <p role="status">{message}</p>}
  </fieldset>;
}
