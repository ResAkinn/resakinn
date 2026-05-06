from flask import Flask, render_template, request, jsonify, send_file
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os
from datetime import datetime

app = Flask(__name__)
app.config['JSON_SORT_KEYS'] = False

# File path untuk Excel
EXCEL_FILE = 'gudang_data.xlsx'

def init_excel():
    """Inisialisasi file Excel jika belum ada"""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Barang"
        ws.append(['ID', 'Nama Barang', 'Satuan', 'Stok', 'Tanggal Input'])
        wb.save(EXCEL_FILE)

def get_all_barang():
    """Ambil semua barang dari Excel"""
    init_excel()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    barang_list = []
    for row in ws.iter_rows(min_row=2, values_only=False):
        if row[0].value:
            barang_list.append({
                'id': row[0].value,
                'nama': row[1].value,
                'satuan': row[2].value,
                'stok': row[3].value if row[3].value else 0,
                'tanggal': row[4].value
            })
    return barang_list

def get_barang_by_id(barang_id):
    """Cari barang berdasarkan ID"""
    for barang in get_all_barang():
        if barang['id'] == barang_id:
            return barang
    return None

def tambah_barang(nama, satuan, stok_awal=0):
    """Tambah barang baru"""
    init_excel()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    
    # Cari ID terbesar
    max_id = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0]:
            max_id = max(max_id, int(row[0]))
    
    new_id = max_id + 1
    ws.append([new_id, nama, satuan, stok_awal, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    wb.save(EXCEL_FILE)
    return new_id

def update_stok(barang_id, stok_baru):
    """Update stok barang"""
    init_excel()
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    
    for row in ws.iter_rows(min_row=2):
        if row[0].value == barang_id:
            row[3].value = stok_baru
            break
    
    wb.save(EXCEL_FILE)

def get_statistik():
    """Hitung statistik gudang"""
    barang_list = get_all_barang()
    total_barang = len(barang_list)
    total_stok = sum(b['stok'] for b in barang_list)
    
    return {
        'total_barang': total_barang,
        'total_stok': total_stok,
        'barang_list': barang_list
    }

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/statistik')
def api_statistik():
    """API untuk mendapatkan statistik"""
    stats = get_statistik()
    return jsonify(stats)

@app.route('/api/barang', methods=['GET', 'POST'])
def api_barang():
    """API untuk manage barang"""
    if request.method == 'POST':
        data = request.get_json()
        nama = data.get('nama')
        satuan = data.get('satuan', 'pcs')
        stok = int(data.get('stok', 0))
        
        if not nama:
            return jsonify({'error': 'Nama barang harus diisi'}), 400
        
        barang_id = tambah_barang(nama, satuan, stok)
        return jsonify({'success': True, 'id': barang_id, 'message': 'Barang berhasil ditambahkan'})
    
    else:  # GET
        barang_list = get_all_barang()
        return jsonify(barang_list)

@app.route('/api/barang-masuk', methods=['POST'])
def api_barang_masuk():
    """API untuk catat barang masuk"""
    data = request.get_json()
    barang_id = int(data.get('barang_id'))
    jumlah = int(data.get('jumlah', 1))
    
    barang = get_barang_by_id(barang_id)
    if not barang:
        return jsonify({'error': 'Barang tidak ditemukan'}), 404
    
    stok_baru = barang['stok'] + jumlah
    update_stok(barang_id, stok_baru)
    
    return jsonify({
        'success': True,
        'message': f"{jumlah} {barang['satuan']} '{barang['nama']}' masuk. Stok sekarang: {stok_baru}"
    })

@app.route('/api/barang-keluar', methods=['POST'])
def api_barang_keluar():
    """API untuk catat barang keluar"""
    data = request.get_json()
    barang_id = int(data.get('barang_id'))
    jumlah = int(data.get('jumlah', 1))
    
    barang = get_barang_by_id(barang_id)
    if not barang:
        return jsonify({'error': 'Barang tidak ditemukan'}), 404
    
    if barang['stok'] < jumlah:
        return jsonify({
            'error': f"Stok tidak cukup! Stok tersedia: {barang['stok']} {barang['satuan']}"
        }), 400
    
    stok_baru = barang['stok'] - jumlah
    update_stok(barang_id, stok_baru)
    
    return jsonify({
        'success': True,
        'message': f"{jumlah} {barang['satuan']} '{barang['nama']}' keluar. Stok sekarang: {stok_baru}"
    })

@app.route('/api/export-excel')
def api_export_excel():
    """API untuk export data ke Excel"""
    try:
        return send_file(EXCEL_FILE, as_attachment=True, download_name=f'gudang_{datetime.now().strftime("%Y%m%d")}.xlsx')
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    init_excel()
    app.run(debug=True, port=5000)
