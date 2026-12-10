import logging
import os

import uvicorn

logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")

if __name__ == "__main__":
    uvicorn.run(
        "document_service.app:create_app",
        factory=True,
        host=os.getenv("DOCUMENT_HOST", "0.0.0.0"),
        port=int(os.getenv("DOCUMENT_PORT", "8000")),
        workers=1,
        access_log=False,
    )
