# -*- coding: utf-8 -*-
# Lời thuyết minh cho từng slide (vai trò trainer), viết để đọc bằng TTS tiếng Việt.
# Quy tắc: câu ngắn, không ký hiệu, viết tắt được phiên âm, số đọc thành lời.
# PAD: số giây im lặng thêm sau lời đọc (slide câu hỏi).

N = {
1: "Xin chào các bạn. Chào mừng các bạn đến với khóa đào tạo Đi Em AY AI SI, cấp đai trắng. "
   "Khóa học có một mục tiêu rất rõ: để sự cố không quay lại lần thứ hai. "
   "Mọi ví dụ trong bài đều lấy từ sự cố thật tại nhà máy cà phê hòa tan sấy lạnh của chúng ta. "
   "Tên người, tên khách hàng và mã lô đã được ẩn, số liệu đã làm tròn. "
   "Cuối khóa, mỗi nhóm sẽ chọn một sự cố lặp lại để làm thành dự án thật.",

2: "Các bạn có thấy quen không? Lại lỗi tỷ trọng, chắc ca đêm chỉnh ni tơ sai. "
   "Đã đào tạo lại rồi, mà tháng sau lỗi vẫn quay lại. "
   "Có kết quả kiểm tra chất lượng thì hàng đã sấy xong bốn tiếng rồi. "
   "Trong mười hai tháng, nhà máy có bảy mươi tư hồ sơ phân tích nguyên nhân. "
   "Khoảng hai phần ba là sự cố chất lượng. Và nhiều lỗi lặp lại từ ba lần trở lên với cùng một nguyên nhân. "
   "Vấn đề không phải chúng ta phân tích kém. Sự cố lặp lại cần một cách làm có hệ thống hơn. "
   "Đó chính là Đi Em AY AI SI: tìm vì sao lỗi quay lại, và chặn nó dứt điểm.",

3: "Hãy cùng đi theo hành trình của hạt cà phê. "
   "Từ rang và trích ly, cô đặc, tạo bọt bằng ni tơ, cấp đông và nghiền, sấy thăng hoa, cho đến kiểm tra và đóng gói. "
   "Con số trong vòng đỏ là số hồ sơ sự cố chất lượng trong một năm ở mỗi công đoạn. "
   "Tạo bọt có tám hồ sơ về tỷ trọng. Sấy thăng hoa có tám hồ sơ về ẩm và hàng hai màu. "
   "Bao bì và nhãn nhiều nhất, mười hồ sơ. "
   "Các bạn hãy tự hỏi: công đoạn của mình đang nằm ở đâu trên bản đồ này?",

4: "Sau khóa học, chúng ta mong các bạn đạt bốn điều. "
   "Thứ nhất, hiểu Đi Em AY AI SI khác gì so với phân tích nhanh một sự cố. "
   "Thứ hai, dùng được tám công cụ cơ bản. "
   "Thứ ba, tự dẫn dắt một dự án thật. "
   "Và thứ tư, giữ được kết quả để lỗi không quay lại. "
   "Khi xuống xưởng, các bạn nhớ an toàn: mặc bảo hộ, tuân thủ thực hành sản xuất tốt, "
   "không mang đồ rời vào khu sản phẩm hở, và luôn đi theo cặp trong phòng lạnh.",

5: "Đi Em AY AI SI thật ra chỉ là năm câu hỏi đơn giản. "
   "Xác định: vấn đề là gì, lớn cỡ nào. "
   "Đo lường: lỗi xảy ra ở đâu, khi nào nhiều nhất. "
   "Phân tích: tại sao, và bằng chứng ở đâu. "
   "Cải tiến: làm gì để hết lỗi. "
   "Kiểm soát: làm sao giữ được. "
   "Các bạn không cần nhớ tên tiếng Anh, chỉ cần nhớ năm câu hỏi này. "
   "Và nếu chưa đạt, quay lại bước đo lường hoặc phân tích. Điều đó hoàn toàn bình thường.",

6: "Nhưng không phải chuyện gì cũng cần Đi Em AY AI SI. "
   "Nguyên nhân đã rõ thì sửa ngay. Ví dụ đèn pin rơi vào máy nghiền, chúng ta chuyển sang dùng đèn đội đầu. "
   "Lỗi lặp lại, nguyên nhân chưa rõ, nằm trong một công đoạn, như lỗi tỷ trọng sau chuyển đổi, là đề tài đai trắng. "
   "Lỗi liên quan nhiều nguồn, nhiều công đoạn, như vi sinh trong dịch đặc, cần cấp đai cao hơn. "
   "Nguyên nhân càng phức tạp, cấp độ càng cao.",

7: "Đây là năm thói quen của những nhà máy giải quyết sự cố giỏi. "
   "Một, đi xem tận nơi trước, kết luận sau. "
   "Hai, lỗi do người chưa phải là nguyên nhân gốc. "
   "Ba, tính thời gian chuyển đổi cho đến khi ra được pa lét đạt đầu tiên. "
   "Bốn, để máy và dữ liệu tìm chỗ nghi ngờ, còn con người đi kiểm chứng. "
   "Và năm, người quản lý hỏi thay vì ra lệnh. "
   "Mỗi thói quen này sẽ gặp lại ở từng bước trong khóa học.",

8: "Bước đầu tiên là Xác định. Câu hỏi: vấn đề là gì, và lớn cỡ nào. "
   "Kết quả của bước này là một bản điều lệ dự án dài một trang, được người bảo trợ ký duyệt. "
   "Trong suốt khóa học, chúng ta sẽ theo một tình huống: thành phẩm sấy lạnh bị vượt ngưỡng tỷ trọng, "
   "lặp lại nhiều lần trong năm, phần lớn sau khi chuyển đổi đơn hàng.",

9: "Việc đầu tiên là khoanh vùng vấn đề bằng hai cột: là, và không phải. "
   "Cái gì? Là tỷ trọng từ hai trăm bốn mốt đến hai trăm bốn tám gam một lít. Không phải lỗi ẩm hay màu. "
   "Ở đâu? Là khu tạo bọt. Không phải buồng sấy. "
   "Khi nào? Là hai đến sáu giờ sau chuyển đổi đơn hàng. Không xảy ra khi chạy ổn định. "
   "Bao nhiêu? Sáu tấn mỗi tháng, trong khi tháng tốt nhất chỉ một tấn. "
   "Cột không phải quan trọng không kém, vì nó cho ta biết nên nghi ngờ ở đâu. "
   "Hãy điền bảng này tại xưởng, bằng điều mình thấy, không phải điều mình nghĩ.",

10: "Tiếp theo, hãy vẽ dữ liệu ra để thấy. "
    "Biểu đồ theo tháng cho thấy lỗi dao động mạnh, có tháng lên hơn tám tấn. "
    "Hiện trạng trung bình là sáu tấn mỗi tháng. Tháng tốt nhất là một tấn. "
    "Chúng ta đặt mục tiêu thu hẹp một nửa khoảng cách đó, tức là xuống ba phẩy năm tấn mỗi tháng. "
    "Một mục tiêu đầy đủ phải có ba phần: cái gì, bao nhiêu, và khi nào. "
    "Ở đây là giảm hàng vượt ngưỡng tỷ trọng từ sáu xuống ba phẩy năm tấn mỗi tháng, trước ngày ba mươi tháng chín.",

11: "Tất cả được gói gọn trong bản điều lệ dự án một trang. "
    "Gồm vấn đề, mục tiêu, phạm vi từ bồn dịch đặc đến khu tạo bọt, "
    "lợi ích ước tính khoảng ba trăm triệu đồng mỗi năm, "
    "nhóm năm người gồm quy trình, trưởng ca, cô đặc, kiểm tra chất lượng và người hướng dẫn, "
    "và kế hoạch mười hai tuần. "
    "Bản điều lệ giống như một hợp đồng giữa nhóm và người bảo trợ. "
    "Khi người bảo trợ ký, dự án qua cổng kiểm duyệt đầu tiên.",

12: "Bước thứ hai là Đo lường. Câu hỏi: lỗi xảy ra ở đâu, và khi nào nhiều nhất. "
    "Kết quả mong đợi là một đến hai câu vấn đề trọng tâm. "
    "Chúng ta sẽ thu dữ liệu, chia nhỏ theo ca, theo tình huống vận hành, rồi tìm chỗ tập trung nhất.",

13: "Công cụ đầu tiên là phiếu kiểm tra, ghi ngay khi sự cố xảy ra. "
    "Phiếu phải đơn giản, ghi được trong một phút giữa ca. "
    "Sau sáu tuần, nhóm thấy bảy mươi bảy phần trăm số pa lét lỗi rơi vào lúc chuyển đổi và khởi động đơn hàng. "
    "Một lưu ý quan trọng: hãy kiểm tra thiết bị đo trước khi tin số liệu. "
    "Nhà máy từng có kết quả độ chua báo vượt, nhưng thật ra là do điện cực máy chuẩn độ đã hỏng.",

14: "Từ dữ liệu, chúng ta vẽ biểu đồ Pa rê tô. "
    "Các cột xếp từ lớn đến nhỏ, kèm đường cộng dồn phần trăm. "
    "Hai cột đầu tiên, chuyển đổi và khởi động đơn hàng, chiếm bảy mươi sáu phần trăm lượng hàng lỗi. "
    "Nguyên tắc tám mươi hai mươi: dồn sức vào vài cột lớn nhất, đừng dàn trải. "
    "Vậy nhóm sẽ tập trung vào lúc chuyển đổi.",

15: "Hãy soi kỹ lúc chuyển đổi đơn hàng. "
    "Có năm bước con: xả bồn, nhận dịch mới, đo độ khô của dịch, đặt lưu lượng ni tơ, và đo tỷ trọng bọt. "
    "Hai bước đo độ khô và đặt ni tơ hay bị bỏ qua, hoặc làm theo kinh nghiệm. "
    "Điểm khó của sấy lạnh là phản hồi rất chậm. "
    "Từ lúc tạo bọt đến khi phòng kiểm tra biết kết quả mất bốn đến năm giờ. "
    "Vì vậy mỗi lần chỉnh chỉ nên một bước nhỏ, và chờ đủ thời gian xem kết quả. "
    "Hãy tính chuyển đổi cho đến khi ra pa lét đạt đầu tiên, vì hàng hỏng lúc khởi động cũng là tổn thất chuyển đổi.",

16: "Bây giờ, hãy viết vấn đề trọng tâm trong một câu. "
    "Câu đó cần năm phần: cái gì, bao nhiêu, khi nào, ở đâu, và ai. "
    "Tại khu tạo bọt, trung bình ba phẩy ba tấn mỗi tháng thành phẩm bị vượt ngưỡng tỷ trọng, "
    "trong hai đến sáu giờ đầu sau khi chuyển sang dịch có độ khô khác, ở cả ba ca. "
    "Hãy nhớ: một vấn đề trọng tâm tương ứng với một sơ đồ xương cá.",

17: "Bước thứ ba là Phân tích. Câu hỏi: tại sao, và bằng chứng ở đâu. "
    "Kết quả là nguyên nhân gốc đã được kiểm chứng tại xưởng. "
    "Chúng ta sẽ xuống xưởng, đưa máy về điều kiện chuẩn, rồi dùng xương cá, năm câu hỏi tại sao, và kiểm chứng.",

18: "Việc đầu tiên khi phân tích là xuống xưởng, và đưa máy về chuẩn trước. "
    "Ở khu sấy lạnh, hãy kiểm tra những điều kiện cơ bản: "
    "khe rải khay có bị bột mịn bám không, cửa khóa chân không có đá hay tuyết không, buồng sấy có bị rò chân không không, "
    "dịch vào tạo bọt có giữ đúng năm độ không, và áp ni tơ có đủ năm bar không. "
    "Nhiều lỗi sẽ biến mất ngay khi điều kiện cơ bản được khôi phục. "
    "Như vụ đèn pin rơi vào máy nghiền, chỉ khi xuống xưởng mới thấy thiếu đèn đội đầu.",

19: "Hãy nhìn thật kỹ trước khi kết luận. "
    "Phiếu sự cố thường ghi chung là hàng hai màu. Nhưng soi mẫu thì có hai dạng rất khác nhau. "
    "Dạng thứ nhất, hạt sáng lẫn hạt tối. Lỗi này sinh ra trong buồng sấy, do giai đoạn đầu sấy quá nhanh. "
    "Cách xử lý là hạ nhiệt vài vùng gia nhiệt đầu. "
    "Dạng thứ hai, một hạt có cả mảng sáng và mảng tối. Lỗi này sinh ra ở khâu tạo bọt và cấp đông, do bọt không ổn định. "
    "Ta thấy được ngay trên hạt đông, trước khi sấy. "
    "Cùng một tên lỗi, nhưng là hai bệnh khác nhau. Gộp chung sẽ phân tích sai chỗ.",

20: "Để đặt câu hỏi đúng chỗ, chúng ta cần biết lỗi nào sinh ra ở công đoạn nào. "
    "Tỷ trọng chủ yếu do tạo bọt quyết định. "
    "Màu chịu ảnh hưởng lớn từ cấp đông và áp chân không khi sấy. "
    "Ẩm và đốm ẩm đến từ khâu rải khay và nhiệt độ các vùng sấy. "
    "Bột mịn và bụi đến từ cấp đông và nghiền. "
    "Độ hòa tan phụ thuộc vào tạo bọt và tốc độ cấp đông. "
    "Vậy với lỗi tỷ trọng, hãy bắt đầu ở khu tạo bọt, chưa cần mở buồng sấy.",

21: "Tiếp theo là sơ đồ xương cá, gom mọi khả năng vào sáu nhánh: "
    "con người, máy móc, phương pháp, nguyên liệu, đo lường và môi trường. "
    "Mỗi người viết ý của mình ra giấy, không phê bình, số lượng trước, chất lượng sau. "
    "Tránh những câu làm chết ý tưởng như: thử rồi, máy này vốn vậy, lỗi bộ phận khác. "
    "Nhóm chọn ra ba nguyên nhân nghi ngờ nhất, được đánh dấu sao: "
    "chỉnh ni tơ theo kinh nghiệm, không đo độ khô khi chuyển đổi, và không có bảng ni tơ theo độ khô.",

22: "Với mỗi nguyên nhân nghi ngờ, chúng ta hỏi tại sao, năm lần. "
    "Tỷ trọng bọt cao sau chuyển đổi. Vì ni tơ vẫn giữ thông số của đơn hàng cũ. "
    "Vì không ai biết độ khô của dịch đã tăng từ bốn mươi lăm lên bốn mươi sáu phẩy năm phần trăm. "
    "Vì không đo độ khô khi chuyển đổi. "
    "Và vì quy trình thao tác chuẩn thiếu bước đo độ khô và bảng tra ni tơ. "
    "Hãy dừng khi chạm tới thứ sửa được trong hệ thống, không dừng ở câu vận hành chưa cẩn thận. "
    "Hành động là thêm bước đo độ khô vào quy trình, kèm bảng tỷ trọng bọt theo độ khô.",

23: "Khi thấy kết luận lỗi do vận hành, hãy dừng lại. Đó chưa phải nguyên nhân gốc. "
    "Cách cũ: vận hành quên xả khí, vậy đào tạo lại. Kết quả là lỗi quay lại ba lần mỗi năm. "
    "Cách mới: vì sao người giỏi vẫn quên? Câu trả lời dẫn đến một cửa sổ nhắc việc trên hệ thống điều khiển. Từ đó lỗi hết lặp lại. "
    "Khi thấy lỗi do người, hãy hỏi bốn câu: việc này có dễ nhầm, dễ quên không? "
    "Có áp lực hay thiếu người không? Có gì nhắc đúng lúc không? Và người làm có hiểu tại sao không?",

24: "Mỗi nguyên nhân cần một bằng chứng. "
    "Nhóm đối chiếu mười lần chuyển đổi. Tám trên mười lần độ khô thay đổi mà không chỉnh ni tơ đều bị lỗi. Nguyên nhân này được xác nhận. "
    "Phối trộn hàng lỗi tỷ lệ cao từ hai mươi phần trăm trở lên làm tỷ trọng tăng thêm sáu đến mười gam một lít. Cũng được xác nhận. "
    "Ngược lại, cân đo tỷ trọng lệch không quá một gam, và áp ni tơ đạt chuẩn phần lớn thời gian. Hai nguyên nhân này bị loại. "
    "Dữ liệu và trí tuệ nhân tạo giúp tìm chỗ nghi ngờ rất nhanh. Nhưng tương quan chưa phải nguyên nhân. Hãy kết luận khi thấy tận mắt.",

25: "Bước thứ tư là Cải tiến. Câu hỏi: làm gì để hết lỗi. "
    "Kết quả là giải pháp đã làm xong, có số liệu trước và sau. "
    "Mỗi nguyên nhân gốc cần một giải pháp. Hãy thử nhỏ trước, một ca hoặc vài lần chuyển đổi, rồi mới mở rộng.",

26: "Có nhiều ý tưởng, vậy làm gì trước? Chúng ta dùng ma trận tác động và nỗ lực. "
    "Ô tác động cao, nỗ lực thấp là làm ngay: đo độ khô khi chuyển đổi, bảng ni tơ theo độ khô, và ma trận phối trộn. "
    "Ô tác động cao, nỗ lực cao thì lên kế hoạch, như lắp biến tần cánh khuấy hay cảnh báo tỷ trọng trên hệ thống. "
    "Tác động thấp, nỗ lực thấp thì làm khi rảnh tay. "
    "Còn đo thành phẩm mỗi ba mươi phút tốn nhiều công mà ít tác dụng, nên bỏ qua.",

27: "Mỗi giải pháp được đưa vào kế hoạch hành động. "
    "Mỗi việc có một người chịu trách nhiệm, một hạn chót và một trạng thái rõ ràng. "
    "Ví dụ, đo độ khô khi chuyển đổi đã xong ở tuần bảy. Bảng ni tơ theo độ khô xong ở tuần tám. "
    "Ma trận phối trộn đang làm. Biến tần cánh khuấy đang chờ hàng. "
    "Hãy cập nhật kế hoạch ở buổi họp nhóm hằng tuần, và báo cho các ca liên quan.",

28: "Và câu hỏi quan trọng nhất: hết lỗi thật chưa? "
    "Sau cải tiến, hàng vượt ngưỡng tỷ trọng giảm từ sáu tấn xuống còn hai tấn mỗi tháng. "
    "Mục tiêu ba phẩy năm tấn đã đạt. Mức giảm là sáu mươi bảy phần trăm. "
    "Lợi ích ròng năm đầu ước tính khoảng bốn trăm triệu đồng, cần xác nhận cùng phòng tài chính. "
    "Lưu ý, phải so sánh cùng chỉ số, cùng cách đo như lúc đầu, và theo dõi ít nhất tám tuần.",

29: "Bước cuối cùng là Kiểm soát. Câu hỏi: làm sao giữ được kết quả. "
    "Kết quả mong đợi là có tiêu chuẩn mới, mọi ca đều được đào tạo, và chủ quy trình nhận bàn giao. "
    "Nhà máy từng có lô nhiễm chéo chỉ vì một ca chưa được đào tạo phương pháp mới. "
    "Vì vậy, hãy kiểm tra hiệu quả đào tạo sau hai đến bốn tuần.",

30: "Để giữ kết quả, hãy nhớ thang chống tái diễn, từ yếu đến mạnh. "
    "Yếu nhất là nhắc nhở, rồi đến đào tạo lại. Cả hai đều dựa vào trí nhớ. "
    "Mạnh hơn là quy trình thao tác chuẩn và bài học một điểm. "
    "Mạnh hơn nữa là thông số chuẩn, như bảng ni tơ theo độ khô. "
    "Và mạnh nhất là cảnh báo hoặc khóa liên động, như cửa sổ nhắc xả khí trên hệ thống điều khiển. "
    "Càng lên cao, càng ít phụ thuộc vào trí nhớ của con người.",

31: "Đây là ví dụ một bài học một điểm, về chỉnh ni tơ khi chuyển đổi đơn hàng. "
    "Một trang giấy, một chủ đề, hình nhiều hơn chữ. "
    "Bên trái là cách làm đúng: đo độ khô, tra bảng, rồi đặt ni tơ. Bên phải là cách sai: giữ ni tơ của đơn hàng cũ. "
    "Quan trọng nhất là dòng vì sao. Độ khô tăng một phần trăm thì cần hạ tỷ trọng bọt khoảng mười lăm gam một lít. "
    "Nếu giữ thông số cũ, hàng sẽ nặng hơn, và bốn đến năm giờ sau mới biết. "
    "Khi người làm hiểu lý do, họ sẽ ít bỏ bước hơn.",

32: "Cuối cùng, hãy giữ thói quen, mười phút mỗi ngày, với năm câu hỏi. "
    "Mục tiêu là gì? Hiện đang ở đâu? Đang vướng gì? Bước tiếp theo là gì? Và khi nào xem lại? "
    "Người quản lý chỉ hỏi, người làm tự tìm câu trả lời. "
    "Duy trì vài tháng, đây sẽ trở thành văn hóa giải quyết vấn đề của cả khu vực.",

33: "Bây giờ đến phần thực hành. Mỗi nhóm chọn một sự cố quen mặt trong danh sách sự cố của nhà máy. "
    "Ví dụ: ẩm và hàng hai màu sau sự cố sấy, nhiễm chéo khi chuyển đổi, hay vật thể lạ trong phòng lạnh. "
    "Nhóm sẽ đi qua mười hai nhiệm vụ, tương ứng với năm bước Đi Em AY AI SI. "
    "Kết quả cuối cùng là một bảng tóm tắt dự án trên một trang khổ A ba, và mỗi nhóm trình bày trong ba phút.",

34: "Hãy cùng kiểm tra nhanh với năm câu hỏi. "
    "Một, mục tiêu đầy đủ gồm những gì? Hai, việc đầu tiên khi phân tích là gì? "
    "Ba, trong ma trận ưu tiên, làm ô nào trước? Bốn, phiếu sự cố ghi lỗi do vận hành, ta nên hỏi tiếp điều gì? "
    "Năm, lỗi lặp lại ba lần dù đã đào tạo, cách nào bền nhất? "
    "Hãy dành vài giây để suy nghĩ nhé. "
    "Đáp án là: câu một chọn B, cái gì, bao nhiêu, khi nào. Câu hai chọn C, xuống xưởng và đưa máy về chuẩn. "
    "Câu ba chọn A, tác động cao và nỗ lực thấp. Câu bốn chọn B, điều gì khiến người ta dễ sai. "
    "Câu năm chọn C, cảnh báo hoặc khóa liên động.",

35: "Nội dung thực hành tốt trong bài được tổng hợp từ các nguồn công khai về cải tiến liên tục, "
    "yếu tố con người, chuyển đổi sản xuất trong ngành thực phẩm, và ứng dụng dữ liệu trong phân tích nguyên nhân. "
    "Danh sách nguồn và giấy phép hình ảnh được ghi trên màn hình.",

36: "Cảm ơn các bạn đã theo dõi. Bây giờ là lúc bắt đầu dự án của chính bạn. "
    "Trong hai tuần tới, hãy chọn một sự cố quen mặt, gặp người bảo trợ, và viết bản điều lệ một trang. "
    "Hãy nhớ ba điều: đi xem tận nơi, nói bằng dữ liệu, và chặn lỗi bằng hệ thống. "
    "Chúc các bạn thành công.",
}

PAD = {2: 2, 34: 0}
