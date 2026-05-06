from app.core import core_temsilci_akilli as core
from fastapi import FastAPI, HTTPException
from pydantic import BaseModel
from app.jobs.job_manager import create_job, get_job, update_job, run_in_thread
from app import config

import os
import time
import pandas as pd

from concurrent.futures import ThreadPoolExecutor, as_completed

from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

from app.services.tff_fiksturden_macid_cek_ENIYI_CALISAN import (
    fikstur_linki_bul,
    macid_linklerini_cek
)

app = FastAPI(
    title="Temsilci Görev Paneli API",
    version="1.0.0"
)


class AnalyzeRequest(BaseModel):
    input_xlsx: str
    klasman_map_file: str | None = None
    output_dir: str | None = None
    force_refresh: bool = False

class AnalyzeByOrganizationsRequest(BaseModel):
    organizations: list[str]
    klasman_map_file: str | None = None
    output_dir: str | None = None
    force_refresh: bool = False

@app.get("/health")
def health_check():
    return {
        "status": "ok",
        "message": "Temsilci Görev Paneli API çalışıyor"
    }


def process_single_match(url, tur, request):
    session = core.create_session()

    try:
        html = None
        err = None

        for attempt in range(config.RETRY_COUNT):
            try:
                html, err = core.fetch_page(
                    url,
                    session,
                    use_cache=not request.force_refresh,
                    force_refresh=request.force_refresh
                )

                if html and not err:
                    break

            except Exception as ex:
                err = str(ex)

            time.sleep(config.RETRY_SLEEP_SECONDS)

        if err or not html:
            return core.MatchData(
                url=url,
                tur=tur,
                hata=f"Veri alınamadı: {err or 'HTML alınamadı'}"
            )

        try:
            return core.parse_match(html, url, tur=tur)
        except Exception as e:
            return core.MatchData(
                url=url,
                tur=tur,
                hata=f"Parse hatası: {type(e).__name__}: {e}"
            )

    except Exception as ex:
        return core.MatchData(
            url=url,
            tur=tur,
            hata=f"Genel hata: {type(ex).__name__}: {ex}"
        )

def real_analysis_worker(job_id: str, request: AnalyzeRequest):
    try:
        update_job(job_id, status="running", progress=5, message="Başlatılıyor...")

        # 1. URL'leri oku
        urls = core.read_urls_from_excel(request.input_xlsx)
        total = len(urls)

        if total == 0:
            raise Exception("Excel'de URL bulunamadı")

        update_job(job_id, progress=10, message=f"{total} URL bulundu")

        # 2. Session oluştur
        session = core.create_session()

        # 3. URL genişletme
        url_items = core.expand_input_urls(
            urls,
            session,
            force_refresh=request.force_refresh
        )

        update_job(job_id, progress=25, message=f"{len(url_items)} maç bulundu")

        # 4. Klasman map
        klasman_map = {}
        if request.klasman_map_file:
            klasman_map = core.load_klasman_map(request.klasman_map_file)

        matches = []
        total_matches = len(url_items)

        with ThreadPoolExecutor(max_workers=config.MAX_WORKERS) as executor:
            future_to_item = {
                executor.submit(process_single_match, url, tur, request): (url, tur)
                for url, tur in url_items
            }

            completed = 0

            for future in as_completed(future_to_item):
                completed += 1

                try:
                    md = future.result()
                except Exception as e:
                    url, tur = future_to_item[future]
                    md = core.MatchData(
                        url=url,
                        tur=tur,
                        hata=f"Parallel işlem hatası: {type(e).__name__}: {e}"
                    )

                matches.append(md)

                progress = 25 + int((completed / max(total_matches, 1)) * 60)

                update_job(
                    job_id,
                    progress=progress,
                    message=f"{completed}/{total_matches} işlendi"
                )

        # 6. Sonuçları oluştur
        detail_df, counts_df, top10_df, lig_sezon_df, month_df, week_df, rep_week_matrix_df = core.build_outputs(
            matches,
            klasman_map
        )

        import os
        import time

        output_base = request.output_dir or str(core.USER_OUTPUT_DIR)
        os.makedirs(output_base, exist_ok=True)

        timestamp = time.strftime("%Y%m%d_%H%M%S")

        excel_path = os.path.join(output_base, f"temsilci_dashboard_{timestamp}.xlsx")
        pdf_path = os.path.join(output_base, f"temsilci_rapor_{timestamp}.pdf")

        # Profesyonel Excel üret
        saved_excel = core.write_excel(
            detail_df,
            counts_df,
            top10_df,
            lig_sezon_df,
            month_df,
            week_df,
            rep_week_matrix_df,
            excel_path,
            klasman_map=klasman_map
        )

        # Dashboard güzelleştirme uygula
        saved_excel = core.apply_dashboard_to_excel(
            saved_excel,
            log_callback=lambda msg: update_job(job_id, message=str(msg)),
            save_as_new_file=True
        )

        # PDF üret
        saved_pdf = core.draw_pdf(
            pdf_path,
            counts_df,
            top10_df,
            lig_sezon_df,
            month_df,
            week_df,
            total_links=len(url_items),
            total_rows=len(detail_df)
        )

        update_job(
            job_id,
            status="completed",
            progress=100,
            message="Analiz tamamlandı",
            result={
                "total_records": len(detail_df),
                "detail_rows": detail_df.fillna("").to_dict(orient="records")
            }
        )

    except Exception as e:
        update_job(
            job_id,
            status="failed",
            progress=100,
            message="Hata oluştu",
            error=str(e)
        )

def analyze_by_organizations_worker(job_id: str, request: AnalyzeByOrganizationsRequest):
    driver = None

    try:
        if not request.organizations:
            raise Exception("En az bir organizasyon seçilmelidir.")

        update_job(job_id, status="running", progress=5, message="Organizasyon bazlı analiz başlatıldı")

        chrome_options = Options()
        chrome_options.add_argument("--headless=new")
        chrome_options.add_argument("--disable-gpu")
        chrome_options.add_argument("--window-size=1920,1080")
        chrome_options.add_argument("--log-level=3")

        driver = webdriver.Chrome(
            service=Service(ChromeDriverManager().install()),
            options=chrome_options
        )

        rows = []
        all_detail_links = set()
        total_org = len(request.organizations)

        for idx, organization in enumerate(request.organizations, start=1):
            update_job(
                job_id,
                status="running",
                progress=5 + int((idx - 1) / total_org * 20),
                message=f"{organization} için fikstür linki aranıyor..."
            )

            fikstur_link = fikstur_linki_bul(driver, organization)

            update_job(
                job_id,
                status="running",
                progress=10 + int((idx - 1) / total_org * 20),
                message=f"{organization} maç detay linkleri çekiliyor..."
            )

            detail_links = macid_linklerini_cek(driver, fikstur_link, organization)

            for detail_link in sorted(detail_links):
                if detail_link in all_detail_links:
                    continue

                all_detail_links.add(detail_link)
                rows.append({
                    "Organizasyon": organization,
                    "Fikstür Linki": fikstur_link,
                    "Detay Linki": detail_link
                })

        if not rows:
            raise Exception("Hiç maç detay linki bulunamadı.")

        output_base = request.output_dir or str(core.USER_OUTPUT_DIR)
        os.makedirs(output_base, exist_ok=True)

        timestamp = time.strftime("%Y%m%d_%H%M%S")

        full_list_path = os.path.join(
            output_base,
            f"tff_otomatik_linkler_tam_{timestamp}.xlsx"
        )

        clean_input_path = os.path.join(
            output_base,
            f"tff_otomatik_detay_linkleri_{timestamp}.xlsx"
        )

        df_all = pd.DataFrame(rows)
        df_all.to_excel(full_list_path, index=False)

        pd.DataFrame({
            "URL": df_all["Detay Linki"].dropna().astype(str).tolist()
        }).to_excel(clean_input_path, index=False)

        update_job(
            job_id,
            status="running",
            progress=30,
            message=f"{len(df_all)} detay linki bulundu. Analiz başlatılıyor..."
        )

        analyze_request = AnalyzeRequest(
            input_xlsx=clean_input_path,
            klasman_map_file=request.klasman_map_file,
            output_dir=request.output_dir,
            force_refresh=request.force_refresh
        )

        real_analysis_worker(job_id, analyze_request)

    except Exception as e:
        update_job(
            job_id,
            status="failed",
            progress=100,
            message="Organizasyon bazlı analizde hata oluştu",
            error=str(e)
        )

    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass

@app.post("/analyze")
def start_analysis(request: AnalyzeRequest):
    job_id = create_job()
    run_in_thread(real_analysis_worker, job_id, request)

    return {
        "job_id": job_id,
        "status": "created",
        "message": "Analiz kuyruğa alındı"
    }


@app.post("/analyze-by-organizations")
def start_analysis_by_organizations(request: AnalyzeByOrganizationsRequest):
    job_id = create_job()

    run_in_thread(analyze_by_organizations_worker, job_id, request)

    return {
        "job_id": job_id,
        "status": "created",
        "message": "Organizasyon bazlı analiz kuyruğa alındı"
    }

@app.get("/jobs/{job_id}")
def job_status(job_id: str):
    job = get_job(job_id)

    if not job:
        raise HTTPException(status_code=404, detail="İş bulunamadı")

    return job