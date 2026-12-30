import { useState } from 'react';
import { Copy, ExternalLink, Link2, Phone, Plus, Trash2 } from 'lucide-react';
import type { ContactItem, ReferenceLink } from '../../types/app';
import { createId } from '../../lib/utils';

interface ContactsViewProps {
  contacts: ContactItem[];
  links: ReferenceLink[];
  onChangeContacts: (contacts: ContactItem[]) => void;
  onChangeLinks: (links: ReferenceLink[]) => void;
  notify: (text: string, tone?: 'success' | 'info' | 'warning') => void;
}

const CONTACT_GROUPS: ContactItem['group'][] = [
  'Chủ đầu tư',
  'Nhà thầu & Đội',
  'Vật tư',
  'Cơ quan',
  'Khác',
];

export function ContactsView({
  contacts,
  links,
  onChangeContacts,
  onChangeLinks,
  notify,
}: ContactsViewProps) {
  const [name, setName] = useState('');
  const [role, setRole] = useState('');
  const [phone, setPhone] = useState('');
  const [group, setGroup] = useState<ContactItem['group']>('Vật tư');
  const [note, setNote] = useState('');

  const [linkTitle, setLinkTitle] = useState('');
  const [linkUrl, setLinkUrl] = useState('');
  const [linkCat, setLinkCat] = useState('Kho hồ sơ');

  const addContact = (e: React.FormEvent) => {
    e.preventDefault();
    if (!name.trim() || !phone.trim()) {
      notify('Vui lòng nhập tên và số điện thoại.', 'warning');
      return;
    }
    onChangeContacts([
      {
        id: createId('ct'),
        name: name.trim(),
        role: role.trim(),
        phone: phone.trim(),
        group,
        note: note.trim(),
      },
      ...contacts,
    ]);
    setName('');
    setRole('');
    setPhone('');
    setNote('');
    notify('Đã lưu liên hệ mới.', 'success');
  };

  const addLink = (e: React.FormEvent) => {
    e.preventDefault();
    if (!linkTitle.trim() || !linkUrl.trim()) {
      notify('Vui lòng nhập tên tài liệu và đường dẫn.', 'warning');
      return;
    }
    const cleanUrl = linkUrl.trim().startsWith('http') ? linkUrl.trim() : `https://${linkUrl.trim()}`;
    onChangeLinks([
      {
        id: createId('lnk'),
        title: linkTitle.trim(),
        url: cleanUrl,
        category: linkCat.trim() || 'Tài liệu',
        note: '',
      },
      ...links,
    ]);
    setLinkTitle('');
    setLinkUrl('');
    notify('Đã lưu đường dẫn tài liệu.', 'success');
  };

  const copyPhone = async (p: string) => {
    try {
      await navigator.clipboard.writeText(p);
      notify(`Đã sao chép số: ${p}`, 'success');
    } catch {
      notify('Không sao chép được tự động.', 'warning');
    }
  };

  return (
    <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
      {/* Cột danh bạ */}
      <section className="lg:col-span-7 space-y-4">
        <form onSubmit={addContact} className="draft-card rounded-3xl p-5 space-y-3">
          <h2 className="text-base font-bold text-ink">Thêm danh bạ công việc</h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <input
              type="text"
              placeholder="Tên người / cửa hàng *"
              value={name}
              onChange={(e) => setName(e.target.value)}
              className="rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
            />
            <input
              type="tel"
              placeholder="Số điện thoại *"
              value={phone}
              onChange={(e) => setPhone(e.target.value)}
              className="rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm font-mono text-ink"
            />
            <input
              type="text"
              placeholder="Vai trò (ví dụ: Bán cát đá)"
              value={role}
              onChange={(e) => setRole(e.target.value)}
              className="rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
            />
            <select
              value={group}
              onChange={(e) => setGroup(e.target.value as ContactItem['group'])}
              className="rounded-xl border border-border-line bg-surface-soft px-3 py-2 text-sm text-ink"
            >
              {CONTACT_GROUPS.map((g) => (
                <option key={g} value={g}>
                  {g}
                </option>
              ))}
            </select>
          </div>
          <div className="flex gap-2">
            <input
              type="text"
              placeholder="Ghi chú thêm..."
              value={note}
              onChange={(e) => setNote(e.target.value)}
              className="flex-1 rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
            />
            <button
              type="submit"
              className="btn-hydro inline-flex items-center gap-1.5 rounded-xl px-4 py-2 text-sm font-bold cursor-pointer shrink-0"
            >
              <Plus className="w-4 h-4" />
              <span>Lưu</span>
            </button>
          </div>
        </form>

        <div className="space-y-2.5">
          {contacts.map((ct) => (
            <div key={ct.id} className="draft-card rounded-2xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="min-w-0">
                <div className="flex flex-wrap items-center gap-2">
                  <h3 className="font-bold text-ink text-sm sm:text-base">{ct.name}</h3>
                  <span className="rounded-full bg-hydro-light px-2.5 py-0.5 text-[11px] font-bold text-hydro">
                    {ct.group}
                  </span>
                </div>
                {ct.role && <p className="text-xs text-ink-muted mt-0.5">{ct.role}</p>}
                {ct.note && <p className="text-xs text-ink-muted/80 mt-0.5">{ct.note}</p>}
              </div>

              <div className="flex items-center gap-2 shrink-0">
                <a
                  href={`tel:${ct.phone.replace(/\s+/g, '')}`}
                  className="btn-brass inline-flex items-center gap-1.5 rounded-xl px-3 py-2 text-xs font-bold font-mono"
                >
                  <Phone className="w-3.5 h-3.5" />
                  <span>{ct.phone}</span>
                </a>
                <button
                  onClick={() => copyPhone(ct.phone)}
                  className="btn-paper rounded-xl p-2 text-hydro cursor-pointer"
                  aria-label="Sao chép số điện thoại"
                >
                  <Copy className="w-4 h-4" />
                </button>
                <button
                  onClick={() => {
                    onChangeContacts(contacts.filter((c) => c.id !== ct.id));
                    notify('Đã xóa liên hệ.', 'info');
                  }}
                  className="rounded-xl p-2 text-ink-muted hover:bg-brick-light hover:text-brick transition-colors cursor-pointer"
                  aria-label="Xóa liên hệ"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            </div>
          ))}
        </div>
      </section>

      {/* Cột đường dẫn tài liệu */}
      <section className="lg:col-span-5 space-y-4">
        <form onSubmit={addLink} className="draft-card rounded-3xl p-5 space-y-3">
          <h2 className="text-base font-bold text-ink flex items-center gap-2">
            <Link2 className="w-4 h-4 text-hydro" />
            <span>Lưu đường dẫn hồ sơ & tài liệu</span>
          </h2>
          <input
            type="text"
            placeholder="Tên tài liệu (VD: Drive công trình A)"
            value={linkTitle}
            onChange={(e) => setLinkTitle(e.target.value)}
            className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
          />
          <input
            type="text"
            placeholder="Đường dẫn (https://...)"
            value={linkUrl}
            onChange={(e) => setLinkUrl(e.target.value)}
            className="w-full rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
          />
          <div className="flex gap-2">
            <input
              type="text"
              placeholder="Nhóm (Kho hồ sơ, Văn bản...)"
              value={linkCat}
              onChange={(e) => setLinkCat(e.target.value)}
              className="flex-1 rounded-xl border border-border-line bg-surface-soft px-3.5 py-2 text-sm text-ink"
            />
            <button
              type="submit"
              className="btn-paper rounded-xl px-4 py-2 text-sm font-bold text-hydro cursor-pointer shrink-0"
            >
              Thêm
            </button>
          </div>
        </form>

        <div className="space-y-2.5">
          {links.map((lnk) => (
            <div key={lnk.id} className="draft-card rounded-2xl p-4 flex items-center justify-between gap-3">
              <div className="min-w-0">
                <span className="text-[11px] font-bold text-amber-dark">{lnk.category}</span>
                <p className="font-bold text-sm text-ink truncate">{lnk.title}</p>
                <p className="text-xs text-ink-muted truncate">{lnk.url}</p>
              </div>
              <div className="flex items-center gap-1.5 shrink-0">
                <a
                  href={lnk.url}
                  target="_blank"
                  rel="noreferrer"
                  className="btn-paper rounded-xl p-2 text-hydro"
                  aria-label="Mở liên kết"
                >
                  <ExternalLink className="w-4 h-4" />
                </a>
                <button
                  onClick={() => {
                    onChangeLinks(links.filter((l) => l.id !== lnk.id));
                    notify('Đã xóa liên kết.', 'info');
                  }}
                  className="rounded-xl p-2 text-ink-muted hover:bg-brick-light hover:text-brick cursor-pointer"
                  aria-label="Xóa liên kết"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </div>
            </div>
          ))}
        </div>
      </section>
    </div>
  );
}
