package org.traccar.sms;

import org.junit.Test;
import org.mockito.ArgumentCaptor;
import software.amazon.awssdk.services.sns.SnsAsyncClient;
import software.amazon.awssdk.services.sns.model.PublishRequest;
import software.amazon.awssdk.services.sns.model.PublishResponse;

import java.util.concurrent.CompletableFuture;

import static org.junit.Assert.assertEquals;
import static org.mockito.Mockito.mock;
import static org.mockito.Mockito.when;

public class SnsSmsClientTest {

    @Test
    public void testPublish() {
        var client = mock(SnsAsyncClient.class);
        var request = ArgumentCaptor.forClass(PublishRequest.class);
        when(client.publish(request.capture())).thenReturn(
                CompletableFuture.completedFuture(PublishResponse.builder().build()));
        new SnsSmsClient(client).sendMessage("+12025550123", "test", false);
        var value = request.getValue();
        assertEquals("+12025550123", value.phoneNumber());
        assertEquals("test", value.message());
        assertEquals("SNS", value.messageAttributes().get("AWS.SNS.SMS.SenderID").stringValue());
        assertEquals("Transactional", value.messageAttributes().get("AWS.SNS.SMS.SMSType").stringValue());
    }
}
