from flask import Flask, jsonify
from playwright.async_api import async_playwright
import asyncio
import re
import os
from pptx import Presentation

app = Flask(__name__)

async def ml(page):
    url = "https://www.mercadolivre.com.br/"
    
    try:
        await page.goto(url, wait_until="networkidle", timeout=30000)
        print("Página home do Mercado Livre carregada com sucesso")
    except Exception as e:
        print(f"Erro ao carregar página: {e}")
        return False
    
    try:
        await page.wait_for_selector(".nav-logo", timeout=10000)
        print("Logo do Mercado Livre encontrado - página carregada")
        
        search_box = await page.query_selector(".nav-search-input")
        if search_box:
            print("Caixa de pesquisa encontrada")
        
    except Exception as e:
        print(f"Erro ao verificar elementos da página: {e}")
        return False
    
    try:
        search_combobox = page.get_by_role("combobox", name="Digite o que você quer")
        await search_combobox.click()
        await search_combobox.fill("memoria ram sodimm 32gb ddr5")
        await search_combobox.press("Enter")
        
        # Aguarda o carregamento dos resultados
        await page.wait_for_load_state("networkidle")

        await page.locator('xpath=//*[@id="listing"]/div[3]/div/div/div[2]/div[1]/main/div[1]/article/a/img').click()
    except Exception as e:
        print(f"Erro ao interagir com a caixa de pesquisa: {e}")
        return False
    
    try:
        await page.wait_for_selector("link", name="Memória RAM Kingston Fury Impact 32gb 5600mts Sodimm Ddr5", exact=True).click()
        preco = await page.locator("#price").inner_text()
        print("Preço coletado:", preco)
    except:
        print("Produto nao encontrado")

async def kabum(page):
    url = "https://www.kabum.com.br/"
    
    try:
        await page.goto(url, wait_until="networkidle", timeout=30000)
        print("Página home do Kabum carregada com sucesso")
    except Exception as e:
        print(f"Erro ao carregar página: {e}")
        return False
    
    try:
        search_box = await page.wait_for_selector("#inputBusca")
        if search_box:
            print("Caixa de pesquisa encontrada")
        
    except Exception as e:
        print(f"Erro ao verificar elementos da página: {e}")
        return False
    
    try:
        await page.get_by_test_id("searchbar-search-input").click()
        await page.get_by_test_id("searchbar-search-input").fill("memoria ram sodimm 32gb")
        await page.get_by_test_id("searchbar-search-input").press("Enter")
        
    except Exception as e:
        print(f"Erro ao interagir com a caixa de pesquisa: {e}")
        return False
    
    try:
        await page.wait_for_load_state("networkidle")
        await page.wait_for_selector("a.productLink", timeout=10000)
        prices = []
        total = min(5, await page.locator("a.productLink").count())
        for i in range(total):
            try:
                await page.locator("a.productLink").nth(i).click()
                await page.wait_for_load_state("networkidle")
                price_text = await page.locator(".price-template__text").first.inner_text()
                prices.append(price_text)
                print(f"Preço coletado do anúncio {i+1}: {price_text}")
            except Exception as e:
                print(f"Falha ao abrir ou coletar o anúncio {i+1}: {e}")
            finally:
                try:
                    await page.go_back(wait_until="networkidle")
                    await page.wait_for_selector("a.productLink", timeout=10000)
                except Exception:
                    pass
        print("Preços coletados:", prices)

        def parse_price(text):
            only_nums = re.sub(r"[^\d,\.]", "", text)
            only_nums = only_nums.replace(".", "").replace(",", ".")
            try:
                return float(only_nums)
            except:
                return float("inf")

        prices_sorted = sorted(prices, key=parse_price)

        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[5])
        rows = len(prices_sorted) + 1
        cols = 2
        table = slide.shapes.add_table(rows, cols, 0, 0, prs.slide_width, prs.slide_height).table
        table.cell(0, 0).text = "Loja"
        table.cell(0, 1).text = "Preço"
        for idx, price in enumerate(prices_sorted, start=1):
            table.cell(idx, 0).text = "KABUM"
            table.cell(idx, 1).text = price

        download_path = os.path.join(os.path.expanduser("~"), "Downloads", "kabum_precos.pptx")
        prs.save(download_path)
        print(f"PPTX salvo em: {download_path}")
    except Exception as e:
        print(f"Erro ao abrir o primeiro anúncio: {e}")
        return False, []
    return True, prices_sorted
    
@app.route("/abrir-mercado-livre", methods=["GET"])
def abrir_home():
    async def run_automation():
        try:
            async with async_playwright() as p:
                browser = await p.chromium.launch(headless=False)
                page = await browser.new_page()
                
                # Set user agent
                await page.set_extra_http_headers({
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
                })

                success = await ml(page)
                
                if success:
                    # Aguarda um pouco para ver os resultados
                    await page.wait_for_timeout(5000)
                    await browser.close()
                    
                    return {
                        "status": "success",
                        "message": "Home do Mercado Livre aberta com sucesso"
                    }
                else:
                    await browser.close()
                    return {
                        "status": "error",
                        "message": "Falha ao carregar a home do Mercado Livre"
                    }

        except Exception as e:
            return {"status": "error", "message": str(e)}
    
    try:
        result = asyncio.run(run_automation())
        if result["status"] == "error":
            return jsonify(result), 500
        return jsonify(result)
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/kabum", methods=["GET"])
def abrir_kabum():
    async def run_automation():
        try:
            async with async_playwright() as p:
                browser = await p.chromium.launch(headless=False)
                page = await browser.new_page()
                
                # Set user agent
                await page.set_extra_http_headers({
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
                })

                success, prices = await kabum(page)
                if success:
                    # Aguarda um pouco para ver os resultados
                    await page.wait_for_timeout(5000)
                    await browser.close()
                    
                    return {
                        "status": "success",
                        "message": "Home do Kabum aberta com sucesso",
                        "prices": prices
                    }
                else:
                    await browser.close()
                    return {
                        "status": "error",
                        "message": "Falha ao carregar a home do Kabum"
                    }

        except Exception as e:
            return {"status": "error", "message": str(e)}
    
    try:
        result = asyncio.run(run_automation())
        if result["status"] == "error":
            return jsonify(result), 500
        return jsonify(result)
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

if __name__ == "__main__":
    app.run(port=5001)