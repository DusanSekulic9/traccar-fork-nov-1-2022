/*
 * Copyright 2021 - 2022 Anton Tananaev (anton@traccar.org)
 * Copyright 2021 Subodh Ranadive (subodhranadive3103@gmail.com)
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */
package org.traccar.sms;

import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.traccar.config.Config;
import org.traccar.config.Keys;

import software.amazon.awssdk.auth.credentials.AwsBasicCredentials;
import software.amazon.awssdk.auth.credentials.StaticCredentialsProvider;
import software.amazon.awssdk.regions.Region;
import software.amazon.awssdk.services.sns.SnsAsyncClient;
import software.amazon.awssdk.services.sns.model.MessageAttributeValue;
import software.amazon.awssdk.services.sns.model.PublishRequest;

import java.util.Map;

public class SnsSmsClient implements SmsManager {
    private static final Logger LOGGER = LoggerFactory.getLogger(SnsSmsClient.class);

    private final SnsAsyncClient snsClient;

    public SnsSmsClient(Config config) {
        this(SnsAsyncClient.builder()
                .region(Region.of(config.getString(Keys.SMS_AWS_REGION)))
                .credentialsProvider(StaticCredentialsProvider.create(AwsBasicCredentials.create(
                        config.getString(Keys.SMS_AWS_ACCESS), config.getString(Keys.SMS_AWS_SECRET))))
                .build());
    }

    SnsSmsClient(SnsAsyncClient snsClient) {
        this.snsClient = snsClient;
    }

    private static MessageAttributeValue stringAttribute(String value) {
        return MessageAttributeValue.builder().dataType("String").stringValue(value).build();
    }

    @Override
    public void sendMessage(String destAddress, String message, boolean command) {
        var request = PublishRequest.builder()
                .phoneNumber(destAddress)
                .message(message)
                .messageAttributes(Map.of(
                        "AWS.SNS.SMS.SenderID", stringAttribute("SNS"),
                        "AWS.SNS.SMS.SMSType", stringAttribute("Transactional")))
                .build();
        snsClient.publish(request).whenComplete((response, error) -> {
            if (error != null) {
                LOGGER.error("SMS send failed", error);
            }
        });
    }
}
