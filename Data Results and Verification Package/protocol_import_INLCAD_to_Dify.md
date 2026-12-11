# Dify Configuration and Vectorization Preparation (Cloud / Docker)

> Objective: ① Import the application DSL (e.g., `INLCAD.yml`); ② create a function library knowledge base (e.g., `INLCAD_functions.txt`) and link it to the application.
> Covers **Cloud (hosted service)** and **Docker (self-hosted)**.


## 1. Materials Required

| Material | Purpose |
|---|---|
| `INLCAD.yml` | Dify application / workflow DSL export file, used to import the application |
| `INLCAD_functions.txt` | Function library text, used to create the knowledge base |
| Model providers (LLM + Embedding) | For conversation and vectorization; built into the Cloud version, must be configured by yourself in the Docker version |
| API Key / API URL | Required to call the API after the application is published |

## 2. Dify Installation and Basic Configuration (Docker)

- Official Dify deployment documentation (Docker Compose): https://docs.dify.ai/zh/self-host/quick-start/docker-compose
- Dify repository: https://github.com/langgenius/dify
- Brief workflow: `git clone` → `cd dify/docker` → `cp .env.example .env` → `docker compose up -d` → visit `http://127.0.0.1`, and set up the administrator account on the first visit at `/install`
- Official documentation for basic Dify configuration (account, model providers, etc.): https://docs.dify.ai/zh/guides/model-configuration/model-providers

## 3. Configuring Model Providers (Example: TongYi Qianwen)

Obtaining an API Key (TongYi API generation link):

- Alibaba Cloud Bailian console (activate the service and create an API Key): https://bailian.console.aliyun.com/
- Direct link to the API Key management page: https://bailian.console.aliyun.com/?apiKey=1#/api-key
- Official instructions for obtaining an API Key: https://help.aliyun.com/zh/model-studio/get-api-key

In Dify: avatar at the top right → `Settings` → `Model Providers` → select `TongYi Qianwen` (or use the OpenAI-compatible mode with Base URL `https://dashscope.aliyuncs.com/compatible-mode/v1`) → enter the API Key.

Suggested models: `qwen3.8-flash` for conversation; `text-embedding-v3` for knowledge base embedding.

## 4. INLCAD Import Steps

> **Strongly recommended before import: remove the numeric placeholders from required fields.**
> In `INLCAD_functions.txt`, several **required** fields carry a numeric placeholder (`"NewZ": 0.0 // Required`). If the file is imported unchanged, the LLM may copy the `0.0` as if it were a default and emit an instruction that silently moves geometry or sets a zero value — exactly the behaviour reported in the reviewer’s Required Revision 1. Before creating the knowledge base, replace every numeric placeholder in a required field with an explicit `REQUIRED` token (or `null`), for example `"NewZ": "REQUIRED" // Required`.
>
> Affected functions (13): `ModifyPointTo` (NewX, NewY, NewZ), `ModifyPointBy` (XOffset, YOffset, ZOffset), `CreateHole` (HoleDiameter), `CreateSolidSphere` (Radius), `CreateSurfaceSphere` (Radius), `CreateFillet` (Value), `CreateOffsetPlane` (OffsetDistance), `CreateCylinder` (Radius, Height), `CreateExtrusion` (ExtrusionDepth), `CreatePointXYZ` (X, Y, Z), `MoveModelTo` (X, Y, Z), `RotateModel` (RotationAngle), `ChangeDisplayType` (DisplayType, IsShowHiddenLine).
>
> Note: the unmodified file is kept in this package so that the reported results can be reproduced exactly; use the modified file only for new runs, and state which file was used when comparing numbers.

### 4.1 Create / Import the Knowledge Base

1. From the top navigation, go to `Knowledge` → `Create Knowledge Base` → fill in the name and description
2. `Add Files` to upload `INLCAD_functions.txt`
3. **Chunking settings**: select a chunking strategy (General) and set the chunk length (e.g., 500 tokens) and overlap (e.g., 50). For a function library, chunking along function boundaries is recommended: if the function descriptions are mutually independent, prefer the "General" strategy and confirm the chunking result in the preview
4. **Indexing mode**: select `High Quality`
   - `High Quality` (vectorized): better semantic retrieval; requires an Embedding model and incurs vectorization cost
   - `Economical` (keyword): no Embedding model or vectorization cost, but keyword matching only, with poorer retrieval quality
5. Confirm the Embedding model and start processing; wait until the document status becomes `Completed`
6. The document detail page shows the list of chunks (Chunks); use `Test Retrieval` with a representative question to confirm that the relevant functions can be recalled

### 4.2 Import the Application / Workflow (DSL / YAML)

1. Log into the Web console and go to `Studio` in the top navigation
2. Click `Import DSL File` (formerly "Import from File" / "Import DSL")
3. Select the local file `INLCAD.yml` and click `Create`
4. After a successful import, the application appears in the Studio list; open it and confirm that the orchestration is complete
5. Edit the knowledge base node and select the knowledge base `INLCAD_functions.txt`

### 4.3 Obtain the API Key and Endpoint

1. Open the application → `Access API` → `Create API Key` (shown only once; save it securely)
2. API endpoint: `http://127.0.0.1/v1/chat-messages`; replace it with the actual IP / domain for server deployment
