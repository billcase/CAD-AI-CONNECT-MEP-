# -*- coding: utf-8 -*-
"""
Huong dan tich hop AutoLISP Studio vao cadai_mcp_server.py (chi can them 2 dong).
"""

# 1. Dat file `cadai_autolisp_studio.py` cung thu muc voi `cadai_mcp_server.py`.
# 2. Trong `cadai_mcp_server.py`, sau khi khoi tao `mcp = FastMCP(...)` va `bridge = CADBridge(...)`,
#    them 2 dong sau truoc `mcp.run()`:

from cadai_autolisp_studio import register_autolisp_studio

# register_autolisp_studio(mcp, bridge=bridge)
