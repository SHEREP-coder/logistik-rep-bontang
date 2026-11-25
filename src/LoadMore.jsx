import React, { useEffect, useRef } from 'react';

/* ====================================================================
   Pengganti pager: tabel tampil sebagai satu halaman panjang (tanpa tombol halaman).
   Baris dimuat bertahap dan otomatis saat menggulir mendekati bagian bawah, sehingga tetap ringan
   untuk ribuan baris. "page" di sini berarti jumlah potongan yang sudah dimuat (1 = potongan pertama).
   ==================================================================== */
export const CHUNK = 120;
export const potong = (arr, page) => arr.slice(0, page * CHUNK);

export function LoadMore({ page, setPage, total, dark }) {
  const penanda = useRef(null);
  const tampil = Math.min(page * CHUNK, total);
  const sisa = total > tampil;

  useEffect(() => {
    const el = penanda.current;
    if (!el || !sisa) return undefined;
    // peramban lama tanpa IntersectionObserver: langsung tampilkan semua
    if (typeof IntersectionObserver === 'undefined') { setPage(Math.ceil(total / CHUNK)); return undefined; }
    const io = new IntersectionObserver(
      (entri) => { if (entri.some((e) => e.isIntersecting)) setPage((p) => p + 1); },
      { root: el.closest('.tbl-wrap') || null, rootMargin: '0px 0px 900px 0px' },
    );
    io.observe(el);
    return () => io.disconnect(); // dibuat ulang tiap jumlah baris berubah, agar langsung memuat lagi bila masih terlihat
  }, [tampil, sisa, total, setPage]);

  const n = (v) => Number(v).toLocaleString('id-ID');
  return (
    <>
      <div ref={penanda} style={{ height: 1 }} aria-hidden="true" />
      <div className={`tbl-foot px-4 py-2 border-t flex flex-wrap gap-2 justify-between items-center text-xs ${dark ? 'bg-slate-800 border-slate-700 text-slate-300' : 'bg-white border-slate-200 text-slate-700'}`}>
        <span className="font-semibold">Total: {n(total)} data{sisa ? ` (tampil ${n(tampil)}, sisanya dimuat otomatis saat di-scroll)` : ''}</span>
        {sisa && <button type="button" onClick={() => setPage(Math.ceil(total / CHUNK))} className="px-3 py-1 rounded-lg bg-emerald-600 text-white font-bold shadow">Tampilkan semua</button>}
      </div>
    </>
  );
}
