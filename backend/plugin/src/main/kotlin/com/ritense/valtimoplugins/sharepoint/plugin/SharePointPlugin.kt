/*
 * Copyright 2026 Ritense BV, the Netherlands.
 *
 * Licensed under EUPL, Version 1.2 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 * https://joinup.ec.europa.eu/collection/eupl/eupl-text-eupl-12
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" basis,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

package com.ritense.valtimoplugins.sharepoint.plugin

import com.ritense.plugin.annotation.Plugin
import com.ritense.plugin.annotation.PluginAction
import com.ritense.plugin.annotation.PluginActionProperty
import com.ritense.plugin.annotation.PluginEvent
import com.ritense.plugin.annotation.PluginProperty
import com.ritense.plugin.domain.EventType
import com.ritense.processdocument.domain.impl.OperatonProcessInstanceId
import com.ritense.processdocument.service.ProcessDocumentService
import com.ritense.processlink.domain.ActivityTypeWithEventName.SERVICE_TASK_START
import com.ritense.valtimoplugins.sharepoint.client.MicrosoftGraphClient
import com.ritense.valtimoplugins.sharepoint.service.SharePointService
import com.ritense.zakenapi.resolver.ZaakValueResolverFactory
import io.github.oshai.kotlinlogging.KotlinLogging
import org.operaton.bpm.engine.delegate.DelegateExecution

private val logger = KotlinLogging.logger {}

@Plugin(
    key = "sharepoint-plugin",
    title = "SharePoint Plugin",
    description = "Plugin voor integratie met Microsoft SharePoint voor werkdocumentenbeheer.",
)
open class SharePointPlugin(
    private val sharePointService: SharePointService,
    private val zaakValueResolverFactory: ZaakValueResolverFactory,
    private val processDocumentService: ProcessDocumentService,
) {
    @PluginProperty(key = "tenantId", secret = false)
    lateinit var tenantId: String

    @PluginProperty(key = "clientId", secret = false)
    lateinit var clientId: String

    @PluginProperty(key = "clientSecret", secret = true)
    lateinit var clientSecret: String

    @PluginProperty(key = "hostname", secret = false)
    lateinit var hostname: String

    @PluginProperty(key = "sharePointSiteName", secret = false)
    lateinit var sharePointSiteName: String

    @PluginProperty(key = "baseFolderPath", secret = false)
    lateinit var baseFolderPath: String

    val microsoftGraphClient: MicrosoftGraphClient by lazy {
        logger.debug {
            "Initializing GraphClient with tenantId=$tenantId, clientId=$clientId, hostname=$hostname, siteName=$sharePointSiteName"
        }
        MicrosoftGraphClient.build(tenantId, clientId, clientSecret)
    }

    val driveId: String by lazy {
        logger.info {
            "Initializing driveId with hostname=$hostname, sitepath=$sharePointSiteName, baseFolderPath=$baseFolderPath"
        }
        sharePointService.resolveDriveId(microsoftGraphClient, hostname, sharePointSiteName, baseFolderPath)
    }

    @PluginEvent(invokedOn = [EventType.UPDATE])
    fun onUpdate() {
        sharePointService.evictDriveId(hostname, sharePointSiteName, baseFolderPath)
    }

    @PluginAction(
        key = "create-zaak-folder",
        title = "Maak zaakmap aan in SharePoint",
        description = "Maakt een map aan in SharePoint voor de werkdocumenten van een zaak.",
        activityTypes = [SERVICE_TASK_START],
    )
    open fun createZaakFolder(
        execution: DelegateExecution,
        @PluginActionProperty sharePointZaakFolderProcessVariable: String,
    ) {
        val documentId = execution.businessKey
        val zaakNr = zaakValueResolverFactory.createResolver(documentId).apply("identificatie")

        logger.info { "Creating SharePoint folder for zaak: $zaakNr" }

        val document =
            processDocumentService.getDocument(
                OperatonProcessInstanceId(execution.processInstanceId),
                execution,
            )

        val yearVar = document.createdOn().year.toString()

        val location =
            sharePointService.createZaakFolder(
                graphClient = microsoftGraphClient,
                driveId = driveId,
                dossierDefinitionName = document.definitionId().name(),
                year = yearVar,
                zaaknummer = zaakNr as String,
            )

        execution.setVariable(sharePointZaakFolderProcessVariable, location)
    }

    @PluginAction(
        key = "delete-zaak-folder",
        title = "Verwijder zaakmap in SharePoint",
        description = "Verwijdert de zaakmap in SharePoint inclusief alle inhoud.",
        activityTypes = [SERVICE_TASK_START],
    )
    open fun deleteZaakFolder(execution: DelegateExecution) {
        val documentId = execution.businessKey
        val zaakNr = zaakValueResolverFactory.createResolver(documentId).apply("identificatie")

        logger.info { "Deleting SharePoint folder for zaak: $zaakNr" }

        val document =
            processDocumentService.getDocument(
                OperatonProcessInstanceId(execution.processInstanceId),
                execution,
            )

        sharePointService.deleteZaakFolder(
            graphClient = microsoftGraphClient,
            driveId = driveId,
            dossierDefinitionName = document.definitionId().name(),
            year = document.createdOn().year.toString(),
            zaaknummer = zaakNr as String,
        )
    }
}
