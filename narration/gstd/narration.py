# -*- coding: utf-8 -*-
# Lời thuyết minh bài Go See – Think – Do (vai trò trainer), viết để đọc bằng TTS tiếng Việt.
# Quy tắc: câu ngắn, không ký hiệu, viết tắt được phiên âm, số đọc thành lời.
# Phát âm: GSTD → "Gô Xi Thinh Đu"; DMAIC → "Đi Em AY AI SI".

N = {
1: "Xin chào các bạn. Chào mừng các bạn đến với bài học Gô Xi Thinh Đu, nghĩa là: đi xem, suy nghĩ, và giải quyết. "
   "Đây là phương pháp giải quyết vấn đề cơ bản, dùng cho những vấn đề xảy ra hằng ngày ở xưởng. "
   "Ví dụ xuyên suốt bài là một sự cố quen thuộc tại nhà máy cà phê hòa tan sấy lạnh: khay bị kẹt ở cửa lốc vào buồng sấy. "
   "Số liệu trong bài chỉ để minh họa.",

2: "Các bạn có thấy quen không? Lại kẹt khay ở cửa lốc, gõ đá rồi chạy tiếp thôi. "
   "Tuần trước sửa rồi mà, sao lại bị? "
   "Ai cũng biết nguyên nhân, nhưng không ai ghi lại. "
   "Tin vui là: khoảng tám mươi phần trăm vấn đề hằng ngày có thể giải quyết bằng phương pháp cơ bản này. "
   "Chỉ cần ba bước, một tờ phiếu, và một nhóm nhỏ làm việc ngay tại xưởng. "
   "Mục tiêu là tìm ra gốc, rồi biến bài học thành tiêu chuẩn.",

3: "Không phải vấn đề nào cũng cần một dự án lớn. "
   "Nếu nguyên nhân đã rõ, ví dụ bóng đèn cháy, thì sửa ngay. "
   "Nếu là vấn đề hằng ngày và chưa rõ gốc, như khay kẹt ở cửa lốc, thì dùng Gô Xi Thinh Đu. "
   "Chỉ khi vấn đề lặp lại liên tục và Gô Xi Thinh Đu không tìm ra gốc, chúng ta mới chuyển sang Đi Em AY AI SI. "
   "Hãy nhớ: mặc định là Gô Xi Thinh Đu.",

4: "Vậy khi nào thì mở một Gô Xi Thinh Đu? "
   "Có hai tín hiệu chính từ cuộc họp đánh giá chỉ số: chỉ số không đạt mục tiêu mà chưa rõ nguyên nhân, hoặc chỉ số đang xấu dần. "
   "Ngoài ra, mỗi bộ phận có thể đặt thêm quy tắc riêng: khi hỏng máy lớn, khi có khiếu nại khách hàng, khi dừng máy nhỏ lặp lại, "
   "hoặc khi cần loại bỏ nguồn gây bẩn và điểm khó tiếp cận. "
   "Ở ví dụ của chúng ta, khay kẹt khoảng năm lần mỗi tuần, đó là dừng máy nhỏ lặp lại, nên nhóm mở một Gô Xi Thinh Đu.",

5: "Một Gô Xi Thinh Đu tốt mang lại ba thứ. "
   "Thứ nhất là kết quả: nguyên nhân gốc được loại bỏ. "
   "Thứ hai là tiêu chuẩn: những thay đổi được viết thành quy trình thao tác chuẩn, bài học một điểm, và thông số chuẩn. "
   "Thứ ba là kiến thức: được huấn luyện và chia sẻ cho những người liên quan. "
   "Và hãy làm theo nhóm. Một mình thì gần như không thể, nhưng cả nhóm thì dễ hơn nhiều. "
   "Lâu dài, chúng ta bớt thời gian chữa cháy, để dành thời gian cho việc tạo ra giá trị.",

6: "Đây là toàn bộ quy trình trên một trang. "
   "Khi có vấn đề hoặc chỉ số đỏ, việc đầu tiên là hành động tạm thời để giảm ảnh hưởng. "
   "Sau đó là bước đi xem: mô tả vấn đề, vẽ sơ đồ, dùng công cụ bốn W một H, và kiểm tra tiêu chuẩn. "
   "Tiếp theo là bước suy nghĩ: động não, xương cá, năm câu hỏi tại sao, và kế hoạch hành động. "
   "Cuối cùng là bước giải quyết: kiểm tra ba lần, chuẩn hóa, chia sẻ và nhân rộng. "
   "Sau mỗi bước, người hướng dẫn xác nhận trước khi nhóm đi tiếp. "
   "Nếu vấn đề quay lại trong ba lần kiểm tra, nhóm làm tiếp. Nếu lặp lại liên tục mà vẫn chưa rõ gốc, chuyển sang Đi Em AY AI SI.",

7: "Cả nhóm dùng chung một tờ phiếu, đi cùng từ đầu đến cuối. "
   "Phần đầu là thông tin: khu vực, ngày, trưởng nhóm và thành viên. "
   "Phần đi xem gồm mô tả vấn đề, sơ đồ, bốn W một H, và năm câu hỏi kiểm tra tiêu chuẩn. "
   "Phần suy nghĩ gồm xương cá, năm câu hỏi tại sao, và kế hoạch hành động. "
   "Phần giải quyết gồm ba lần kiểm tra và bốn câu hỏi chuẩn hóa. "
   "Mỗi phần đều có danh sách điểm phải đạt, và chữ ký của người hướng dẫn.",

8: "Bước một: Gô Xi, đi xem. "
   "Câu hỏi của bước này là: vấn đề thật sự là gì, và xảy ra ở đâu? "
   "Kết quả cần có là một vấn đề trọng điểm rõ ràng, và các tiêu chuẩn liên quan đã được kiểm tra.",

9: "Bước đi xem có bốn công cụ, đi từ rộng đến hẹp. "
   "Mô tả vấn đề cho ta biết vấn đề gì, ảnh hưởng chỉ số nào, và đã làm gì tạm thời. "
   "Sơ đồ quy trình giúp khoanh vùng điểm bất thường. "
   "Bốn W một H giúp nêu cụ thể vấn đề trọng điểm. "
   "Kiểm tra tiêu chuẩn cho biết nên hành động ngay, hay chuyển sang bước suy nghĩ. "
   "Mẹo quan trọng: đến tận nơi, xem tận mắt, và nắm sự thật bằng số liệu. Đừng mô tả vấn đề từ phòng họp.",

10: "Hãy bắt đầu bằng mô tả vấn đề. Ghi đúng điều mình nhìn thấy. "
    "Ở ví dụ: khay kẹt ở cửa lốc vào buồng sấy, phải dừng nạp khay. "
    "Chỉ số bị ảnh hưởng là dừng máy nhỏ và hiệu suất thiết bị. "
    "Hành động tạm thời: dừng nạp, lấy khay ra theo quy trình khóa an toàn, và báo trưởng ca. "
    "Ghi rõ ai làm, khi nào, và đã xong chưa. "
    "Một ví dụ khác tại nhà máy: khi hương thành phẩm cao hơn chuẩn, nhóm nếm từng bao lớn và cách ly ngay những bao vượt chuẩn. "
    "Nhớ rằng hành động tạm thời chỉ giảm ảnh hưởng, chưa loại bỏ được gốc.",

11: "Tiếp theo, vẽ sơ đồ quy trình. "
    "Từ máy rải khay, băng tải khay, cửa lốc vào, buồng sấy, cửa lốc ra, đến xả hạt. "
    "Đi xem thực tế, kết hợp với bản vẽ, rồi so với trạng thái hoạt động tốt và thông số chuẩn. "
    "Ở đây, nhóm thấy đá bám trên ray dẫn, và khay bị lệch ngay tại cửa lốc vào. "
    "Khoanh tròn điểm bất thường đó, ghi chú lại, rồi đưa xuống bốn W một H. "
    "Các bạn chỉ cần bốn ký hiệu cơ bản: bắt đầu và kết thúc, hành động, quyết định, và điểm nối.",

12: "Bốn W một H là: cái gì, ở đâu, khi nào, ai, và bao nhiêu. "
    "Cái gì: khay lệch ray và kẹt giữa cửa lốc. "
    "Ở đâu: ray dẫn phía trong cửa lốc vào. "
    "Khi nào: ca ba, sau năm đến sáu giờ chạy liên tục. "
    "Ai: người vận hành sấy, là người phát hiện. Ghi vai trò để hỏi thông tin, không phải để đổ lỗi. "
    "Bao nhiêu: khoảng năm lần mỗi tuần, mỗi lần mười lăm phút. "
    "Gộp lại, ta có một câu vấn đề trọng điểm rõ ràng và có số liệu.",

13: "Trước khi phân tích sâu, hãy kiểm tra tiêu chuẩn bằng năm câu hỏi, theo đúng thứ tự. "
    "Một: có tiêu chuẩn cho vấn đề này không? Nếu không có, chuyển thẳng tới câu năm. "
    "Hai: tiêu chuẩn có được tuân thủ không? Nếu có, chuyển tới câu năm. Nếu không, hỏi câu ba. "
    "Ba: nhân viên đã được đào tạo chưa? Nếu chưa, đào tạo ngay. "
    "Bốn: tiêu chuẩn có dễ hiểu không? Nếu không, sửa lại tiêu chuẩn, thêm hình ảnh đạt và không đạt. "
    "Năm: thông số thiết bị và vật liệu có đúng chuẩn không? Nếu đúng, sang bước suy nghĩ. "
    "Ở ví dụ, đã có phiếu vệ sinh ray mỗi ca và được làm đầy đủ, thông số cửa lốc cũng đạt. Vậy nhóm chuyển sang bước suy nghĩ. "
    "Nhiều vấn đề dừng ngay ở đây, sửa luôn mà không cần phân tích dài.",

14: "Cuối bước đi xem, người hướng dẫn xác nhận theo bốn điểm phải đạt. "
    "Vấn đề trọng điểm rõ ràng bằng bốn W một H. "
    "Sơ đồ khoanh đúng chỗ xảy ra. "
    "Tiêu chuẩn đã được kiểm tra kỹ: tài liệu, đào tạo, tuân thủ thực tế, và tính dễ hiểu. "
    "Và tiêu chuẩn liên quan đã được chia sẻ trong cuộc họp chỉ số. "
    "Đạt đủ thì người hướng dẫn ký và nhóm sang bước suy nghĩ. Chưa đạt thì làm lại bước đi xem.",

15: "Bước hai: Thinh, suy nghĩ. "
    "Câu hỏi của bước này là: tại sao vấn đề xảy ra, và gốc nằm ở đâu? "
    "Kết quả cần có là nguyên nhân gốc đã được kiểm chứng tại xưởng, và một kế hoạch hành động có người, có hạn.",

16: "Nguyên tắc của bước suy nghĩ là: rộng trước, sâu sau. "
    "Động não để nhìn vấn đề từ nhiều góc. "
    "Xương cá để lọc lại những nguyên nhân tác động trực tiếp. "
    "Năm câu hỏi tại sao để đi sâu đến gốc. "
    "Và kế hoạch hành động để biết ai làm gì, khi nào. "
    "Khi động não, mọi ý kiến đều bình đẳng, không có ý nào là ngớ ngẩn. "
    "Hãy dựa trên điều đã thấy ở bước đi xem, gom các ý trùng nhau, và mời người có đủ kiến thức, kinh nghiệm cùng tham gia.",

17: "Biểu đồ xương cá có sáu nhánh: con người, thiết bị, phương pháp, vật liệu, đo lường, và môi trường. "
    "Chỉ ghi nguyên nhân trực tiếp, tức là khi nối với đầu cá, ta thấy liên hệ ngay mà không cần giải thích thêm. "
    "Sau đó, đi xem từng giả thuyết tại hiện trường. Đúng thì khoanh tròn, sai thì gạch bỏ. "
    "Ở ví dụ, ray được đo vẫn đạt, các khay kiểm tra đều phẳng, cảm biến cửa hoạt động đúng, nên các ý đó bị gạch bỏ. "
    "Còn lại hai nguyên nhân đúng: đá bám trên ray, và hạt rơi bám trên ray. Hai nguyên nhân này đi tiếp sang năm câu hỏi tại sao.",

18: "Với năm câu hỏi tại sao, mỗi câu trả lời phải là một điểm bất thường so với chuẩn, và có số liệu. "
    "Nhánh thứ nhất: đá bám trên ray, dày ba đến năm mi li mét. Tại sao? Vì hơi ẩm lọt vào mỗi lần hút chân không cửa lốc. "
    "Tại sao? Vì gioăng cửa lốc ngoài bị rách khoảng mười xen ti mét. "
    "Tại sao không ai phát hiện? Vì gioăng không có trong phiếu kiểm tra. Đó là nguyên nhân gốc số một. "
    "Nhánh thứ hai: khay rải đầy quá mép, vì khe định lượng của máy rải bị bột mịn bám, và khi chạy dài không có bước vệ sinh khe. Đó là gốc số hai. "
    "Có giả thuyết cửa lốc mở lâu hơn chuẩn, nhưng đo mười lần đều trong chuẩn, nên dừng nhánh đó. "
    "Cuối cùng, đọc ngược từ gốc về đầu bằng chữ vì vậy, để chắc chắn không nhảy bước.",

19: "Khi lập kế hoạch hành động, hãy ưu tiên giải pháp kỹ thuật, theo thứ tự từ mạnh đến yếu. "
    "Mạnh nhất là loại bỏ bằng thiết kế. Sau đó là chống sai lỗi. Rồi tiêu chuẩn hóa và trực quan hóa. "
    "Yếu nhất là danh sách kiểm tra, biểu mẫu và quy trình. "
    "Ở ví dụ: thay gioăng ngay, rồi thêm điểm kiểm tra gioăng vào phiếu kiểm tra hằng tuần, có ảnh đạt và không đạt. "
    "Với gốc số hai: lắp tấm chắn hạt ở mép ray, kẻ vạch mức rải chuẩn, và vệ sinh khe định lượng mỗi bốn giờ khi chạy dài. "
    "Mỗi hành động phải đánh vào một nguyên nhân gốc, và có đủ người làm và hạn hoàn thành.",

20: "Cuối bước suy nghĩ, người hướng dẫn kiểm tra năm điểm. "
    "Nguyên nhân trên xương cá tác động trực tiếp đến đầu cá. "
    "Mỗi tầng tại sao là một bất thường có số liệu. "
    "Từng giả thuyết đã được xác nhận đúng hay sai tại hiện trường. "
    "Logic hai chiều: hỏi tại sao theo chiều xuôi, đọc vì vậy theo chiều ngược. "
    "Và hành động loại bỏ trực tiếp nguyên nhân gốc. "
    "Đạt đủ thì ký, và nhóm sang bước giải quyết.",

21: "Bước ba: Đu, giải quyết. "
    "Câu hỏi của bước này là: vấn đề đã hết chưa, và làm sao giữ được? "
    "Kết quả cần có là vấn đề không lặp lại, tiêu chuẩn mới được đào tạo, và được nhân rộng.",

22: "Trước khi đóng một Gô Xi Thinh Đu, cần làm đủ năm việc. "
    "Kiểm tra thành công: ba lần liên tiếp không lặp lại. "
    "Tiêu chuẩn: tạo mới hoặc cập nhật. "
    "Truyền đạt: bài học một điểm và huấn luyện. "
    "Kiểm soát: theo dõi ở họp đầu ca. "
    "Và nhân rộng sang những chỗ tương tự. "
    "Ở ví dụ, ba ca ba liên tiếp không còn kẹt khay. Phiếu kiểm tra mới và bài học một điểm được đào tạo cho cả ba ca, và áp dụng luôn cho cửa lốc ra. "
    "Thiếu tiêu chuẩn và chia sẻ, lỗi sẽ quay lại ở ca khác, máy khác.",

23: "Cần phân biệt kiểm tra thành công và kiểm tra hiệu quả. "
    "Kiểm tra thành công là ba lần liên tiếp không lặp lại. Đạt thì đóng phiếu và bàn giao tiêu chuẩn cho chủ quy trình. Nếu lặp lại trong ba lần, nhóm làm tiếp. "
    "Kiểm tra hiệu quả là năm lần liên tiếp sau khi đóng, để tạo thói quen tuân thủ tiêu chuẩn mới. Nếu lặp lại trong năm lần, mở một phiếu mới. "
    "Một lần nghĩa là một lần lặp lại điều kiện gây lỗi. "
    "Lỗi lúc khởi động thì cần ba lần khởi động. Lỗi trong ca thì cần ba ca liên tục.",

24: "Bước chuẩn hóa và chia sẻ có bốn câu hỏi. "
    "Có tiêu chuẩn mới hoặc cập nhật không? Ví dụ: phiếu kiểm tra hằng tuần thêm điểm kiểm tra gioăng. "
    "Có cần bài học một điểm không? Ví dụ: cách vệ sinh khe định lượng khi chạy dài. "
    "Đã đào tạo và thông tin cho người liên quan chưa? Ví dụ: cả ba ca vận hành sấy và bảo trì cơ. "
    "Có áp dụng được cho chỗ tương tự không? Ví dụ: cửa lốc ra và các buồng sấy còn lại. "
    "Lưu ý: bài học một điểm là phương tiện truyền đạt, không phải tiêu chuẩn. Tiêu chuẩn vẫn phải nằm trong quy trình và thông số.",

25: "Cuối bước giải quyết, người hướng dẫn kiểm tra năm điểm. "
    "Đã kiểm tra ba lần không lặp lại, và ghi rõ ngày. "
    "Có tiêu chuẩn mới. "
    "Mọi người liên quan đã được huấn luyện hoặc chia sẻ. "
    "Đã xét việc nhân rộng. "
    "Và tiêu chuẩn có kế hoạch kiểm tra tuân thủ định kỳ. "
    "Đạt đủ thì ký đóng phiếu, và trưởng nhóm bàn giao cho chủ quy trình.",

26: "Để theo dõi, các khu vực dùng một bảng theo dõi chung trong các cuộc họp. "
    "Mỗi dòng là một vấn đề, mỗi cột là một bước. "
    "Xong đúng hạn và đã được xác nhận thì tô xanh. Trễ hạn thì tô đỏ và đưa lên bảng hành động. "
    "Ở mỗi buổi họp, trưởng nhóm chia sẻ kết quả, người hướng dẫn xác nhận, và nhóm đặt hạn cho bước sau. "
    "Khi xong, tiêu chuẩn mới được đưa vào lịch kiểm tra tuân thủ. "
    "Và nhớ rằng: một ô đỏ không phải để trách, mà là tín hiệu cần hỗ trợ.",

27: "Một vài câu hỏi thường gặp. "
    "Chưa có tiêu chuẩn thì sao? Chuyển qua câu năm rồi sang bước suy nghĩ, và khi kết thúc phải có tiêu chuẩn mới. "
    "Hành động tạm thời đã hết lỗi rồi, có cần làm tiếp không? Có, vì tạm thời chỉ giảm ảnh hưởng, chưa loại bỏ gốc. "
    "Ai làm trưởng nhóm? Người phụ trách khu vực có vấn đề, với người hướng dẫn về phương pháp. "
    "Khi nào chuyển sang Đi Em AY AI SI? Khi vấn đề lặp lại liên tục, làm lại vẫn chưa tìm ra gốc.",

28: "Bây giờ đến phần thực hành. Mỗi nhóm chọn một vấn đề thật ở khu vực của mình. "
    "Ví dụ: bụi vỏ lụa xì ra ở cửa trống rang, nước đọng ở phễu bột hồi lưu, hay khay rải không đều. "
    "Dành khoảng ba mươi phút đi xem tại xưởng, bốn mươi lăm phút cho bước suy nghĩ, "
    "và sau buổi học, thực hiện, kiểm tra ba lần và viết tiêu chuẩn. "
    "Mỗi nhóm trình bày phiếu của mình trong ba phút.",

29: "Cuối cùng, hãy thử kiểm tra nhanh với năm câu hỏi. "
    "Việc đầu tiên khi chỉ số đỏ là gì? "
    "Có chuẩn nhưng không tuân thủ, thì hỏi tiếp điều gì? "
    "Câu trả lời tại sao nào là tốt? "
    "Giải pháp nào được ưu tiên cao nhất? "
    "Và khi nào thì được đóng phiếu? "
    "Hãy dừng video và tự trả lời trước khi xem tiếp.",

30: "Cảm ơn các bạn đã theo dõi. "
    "Hãy bắt đầu từ hôm nay, với một vấn đề ngay tại khu vực của mình. "
    "Đi xem tận nơi. Hỏi tại sao đến tận gốc. Và biến bài học thành tiêu chuẩn. "
    "Chúc các bạn thành công.",
}

PAD = {2: 1, 29: 3}
INTRO = {1, 30}
QUESTION = {2, 29}
SECTION = {8, 15, 21, 27}
