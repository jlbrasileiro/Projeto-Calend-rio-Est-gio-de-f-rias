# app.py
from fastapi import FastAPI, HTTPException
from fastapi.responses import StreamingResponse
from calendar_service import construir_excel_memoria, ConfigCalendario
import uvicorn

app = FastAPI(title="API Calendário PGLS")

@app.post("/api/gerar-calendario-pgls")
def gerar_calendario_endpoint(config: ConfigCalendario):
    """
    Endpoint que recebe as configurações (ano, data de início) 
    e retorna o arquivo .xlsx gerado dinamicamente.
    """
    try:
        arquivo_excel = construir_excel_memoria(config)
        
        nome_arquivo = f"Calendario_PGLS_{config.ano}.xlsx"
        
        return StreamingResponse(
            arquivo_excel,
            headers={
                "Content-Disposition": f'attachment; filename="{nome_arquivo}"'
            },
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

if __name__ == "__main__":
    # Alterado para 127.0.0.1 para garantir que abra no Windows
    print("Servidor rodando! Acesse: http://127.0.0.1:8000/docs")
    uvicorn.run(app, host="127.0.0.1", port=8000)